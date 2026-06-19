import { describe, it, expect, beforeEach, afterEach } from 'vitest';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { PNG } from 'pngjs';
import { P, PmlPackage } from 'openxmlsdkts';
import { pxToEmu } from '../../src/coords.js';
import { RelationshipAllocator } from '../../src/pptx/relationships.js';
import { addSlide, getFirstSlide } from '../../src/pptx/slide.js';
import { SpTreeBuilder, boundsFromPx } from '../../src/pptx/sp-tree.js';
import { buildSolidRoundRect } from '../../src/pptx/shapes.js';
import { openTemplate, writePackage } from '../../src/pptx/template.js';

function makePng(width: number, height: number, rgba: [number, number, number, number]): Buffer {
  const png = new PNG({ width, height });
  for (let i = 0; i < png.data.length; i += 4) {
    png.data[i] = rgba[0];
    png.data[i + 1] = rgba[1];
    png.data[i + 2] = rgba[2];
    png.data[i + 3] = rgba[3];
  }
  return PNG.sync.write(png);
}

async function reopenPptx(filePath: string): Promise<PmlPackage> {
  const buffer = await fs.readFile(filePath);
  return PmlPackage.open(new Blob([buffer]));
}

describe('sp-tree compositor', () => {
  let tmpDir: string;

  beforeEach(async () => {
    tmpDir = await fs.mkdtemp(path.join(os.tmpdir(), 'html2pptx-sp-tree-'));
  });

  afterEach(async () => {
    await fs.rm(tmpDir, { recursive: true, force: true });
  });

  it('creates one-slide deck with solid-fill rounded rect that reopens', async () => {
    const pkg = await openTemplate();
    const pres = (await pkg.presentationPart())!;
    const slide = await getFirstSlide(pres);
    const relAlloc = await RelationshipAllocator.fromPackage(pkg);

    const builder = await SpTreeBuilder.create(pkg, slide, relAlloc);
    const shapeId = builder.getIdAllocator().allocate();
    builder.appendShape(
      buildSolidRoundRect(shapeId, boundsFromPx(100, 80, 200, 120), { r: 255, g: 0, b: 0 }),
    );
    await builder.finalize();

    const outPath = path.join(tmpDir, 'one-shape.pptx');
    await writePackage(pkg, outPath);

    const reopened = await reopenPptx(outPath);
    const slides = await (await reopened.presentationPart())!.slideParts();
    expect(slides).toHaveLength(1);

    const spTree = (await slides[0].getXDocument()).root!.element(P.cSld)!.element(P.spTree)!;
    const shapes = spTree.elements(P.sp);
    expect(shapes).toHaveLength(1);

    const spPr = shapes[0].element(P.spPr)!;
    const xfrmEl = spPr.elements().find((e) => e.name.localName === 'xfrm');
    const offEl = xfrmEl?.elements().find((e) => e.name.localName === 'off');
    expect(offEl?.attribute('x')?.value).toBe(String(pxToEmu(100, 'x')));
    expect(offEl?.attribute('y')?.value).toBe(String(pxToEmu(80, 'y')));
  });

  it('appends p:pic from PNG buffer at correct EMU position', async () => {
    const pkg = await openTemplate();
    const pres = (await pkg.presentationPart())!;
    const slide = await getFirstSlide(pres);
    const relAlloc = await RelationshipAllocator.fromPackage(pkg);

    const png = makePng(40, 30, [0, 128, 255, 255]);
    const bounds = boundsFromPx(50, 60, 40, 30);

    const builder = await SpTreeBuilder.create(pkg, slide, relAlloc);
    await builder.appendPicture(png, bounds, 'test-image');
    await builder.finalize();

    const outPath = path.join(tmpDir, 'with-pic.pptx');
    await writePackage(pkg, outPath);

    const reopened = await reopenPptx(outPath);
    const slidePart = (await (await reopened.presentationPart())!.slideParts())[0];
    const spTree = (await slidePart.getXDocument()).root!.element(P.cSld)!.element(P.spTree)!;
    const pics = spTree.elements(P.pic);
    expect(pics).toHaveLength(1);

    const spPr = pics[0].element(P.spPr)!;
    const xfrmEl = spPr.elements().find((e) => e.name.localName === 'xfrm');
    const offEl = xfrmEl?.elements().find((e) => e.name.localName === 'off');
    const extEl = xfrmEl?.elements().find((e) => e.name.localName === 'ext');
    expect(offEl?.attribute('x')?.value).toBe(String(bounds.x));
    expect(offEl?.attribute('y')?.value).toBe(String(bounds.y));
    expect(extEl?.attribute('cx')?.value).toBe(String(bounds.cx));
    expect(extEl?.attribute('cy')?.value).toBe(String(bounds.cy));

    const mediaParts = reopened.getParts().filter((p) => p.getUri().startsWith('/ppt/media/'));
    expect(mediaParts.length).toBeGreaterThanOrEqual(1);
  });

  it('assigns unique cNvPr@id to 10 shapes on one slide', async () => {
    const pkg = await openTemplate();
    const pres = (await pkg.presentationPart())!;
    const slide = await getFirstSlide(pres);
    const relAlloc = await RelationshipAllocator.fromPackage(pkg);
    const builder = await SpTreeBuilder.create(pkg, slide, relAlloc);

    for (let i = 0; i < 10; i += 1) {
      const id = builder.getIdAllocator().allocate();
      builder.appendShape(
        buildSolidRoundRect(id, boundsFromPx(10 + i * 20, 10, 30, 30), { r: i * 20, g: 100, b: 50 }),
      );
    }
    await builder.finalize();

    const spTree = builder.getSpTree();
    const ids = spTree
      .elements(P.sp)
      .map((sp) => sp.descendants(P.cNvPr).find((el) => el.name === P.cNvPr)?.attribute('id')?.value)
      .filter(Boolean);
    expect(ids).toHaveLength(10);
    expect(new Set(ids).size).toBe(10);
  });

  it('dedupes byte-identical images across slides into one media part', async () => {
    const pkg = await openTemplate();
    const pres = (await pkg.presentationPart())!;
    const relAlloc = await RelationshipAllocator.fromPackage(pkg);

    // Same bytes embedded on two slides — must collapse to a single media part,
    // each slide carrying its own relationship to the shared part (keeps both
    // pictures rendering while shrinking the deck footprint; G0-clean on repair).
    const png = makePng(20, 20, [255, 255, 0, 255]);

    const slide1 = await getFirstSlide(pres);
    const b1 = await SpTreeBuilder.create(pkg, slide1, relAlloc);
    await b1.appendPicture(png, boundsFromPx(10, 10, 20, 20));
    await b1.finalize();

    const slide2 = await addSlide(pkg, pres, relAlloc);
    const b2 = await SpTreeBuilder.create(pkg, slide2, relAlloc);
    await b2.appendPicture(png, boundsFromPx(30, 30, 20, 20));
    await b2.finalize();

    await addSlide(pkg, pres, relAlloc);

    const outPath = path.join(tmpDir, 'three-slides.pptx');
    await writePackage(pkg, outPath);

    const reopened = await reopenPptx(outPath);
    const slides = await (await reopened.presentationPart())!.slideParts();
    expect(slides).toHaveLength(3);

    // Dedup: identical bytes share one media part.
    const mediaParts = reopened.getParts().filter((p) => p.getUri().startsWith('/ppt/media/'));
    expect(mediaParts).toHaveLength(1);

    // Both pictures still render and resolve to the one shared media part.
    for (const slidePart of [slides[0], slides[1]]) {
      const spTree = (await slidePart.getXDocument()).root!.element(P.cSld)!.element(P.spTree)!;
      const pics = spTree.elements(P.pic);
      expect(pics).toHaveLength(1);
      const blip = pics[0].descendants().find((el) => el.name.localName === 'blip');
      const embedId = blip
        ?.attributes()
        .find((a) => a.name.localName === 'embed')?.value;
      expect(embedId).toBeTruthy();
      const rel = (await slidePart.getRelationships()).find((r) => r.getId() === embedId);
      expect(rel).toBeTruthy();
    }
  });

  it('writes distinct media parts for differing image bytes', async () => {
    const pkg = await openTemplate();
    const pres = (await pkg.presentationPart())!;
    const relAlloc = await RelationshipAllocator.fromPackage(pkg);

    const slide = await getFirstSlide(pres);
    const builder = await SpTreeBuilder.create(pkg, slide, relAlloc);
    await builder.appendPicture(makePng(20, 20, [255, 0, 0, 255]), boundsFromPx(10, 10, 20, 20));
    await builder.appendPicture(makePng(20, 20, [0, 0, 255, 255]), boundsFromPx(40, 10, 20, 20));
    await builder.finalize();

    const outPath = path.join(tmpDir, 'distinct-media.pptx');
    await writePackage(pkg, outPath);

    const reopened = await reopenPptx(outPath);
    const mediaParts = reopened.getParts().filter((p) => p.getUri().startsWith('/ppt/media/'));
    expect(mediaParts).toHaveLength(2);
  });

  it('throws descriptive error when template is missing', async () => {
    await expect(openTemplate(path.join(tmpDir, 'nonexistent.pptx'))).rejects.toThrow(
      /Template PPTX not found/,
    );
  });
});
