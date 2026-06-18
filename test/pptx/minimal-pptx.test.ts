import { describe, it, expect, beforeEach, afterEach } from 'vitest';
import { execFile } from 'node:child_process';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { promisify } from 'node:util';
import { PmlPackage } from 'openxmlsdkts';
import { RelationshipAllocator } from '../../src/pptx/relationships.js';
import { getFirstSlide } from '../../src/pptx/slide.js';
import { SpTreeBuilder, boundsFromPx } from '../../src/pptx/sp-tree.js';
import { buildSolidRoundRect } from '../../src/pptx/shapes.js';
import { openTemplate, writePackage } from '../../src/pptx/template.js';

const execFileAsync = promisify(execFile);
const TINY_PNG = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAFgwJ/lP2M9wAAAABJRU5ErkJggg==',
  'base64',
);

function zipEntryPattern(entry: string): string {
  return entry.replace(/[[\]*?]/g, (char) => `\\${char}`);
}

async function readZipPart(pptxPath: string, entry: string): Promise<string> {
  const { stdout } = await execFileAsync('unzip', ['-p', pptxPath, zipEntryPattern(entry)], {
    maxBuffer: 64 * 1024 * 1024,
  });
  return stdout;
}

describe('minimal valid PPTX', () => {
  let tmpDir: string;

  beforeEach(async () => {
    tmpDir = await fs.mkdtemp(path.join(os.tmpdir(), 'html2pptx-minimal-'));
  });

  afterEach(async () => {
    await fs.rm(tmpDir, { recursive: true, force: true });
  });

  it('writes a single-slide deck that passes unzip -t and PmlPackage.open', async () => {
    const pkg = await openTemplate();
    const pres = (await pkg.presentationPart())!;
    const slide = await getFirstSlide(pres);
    const relAlloc = await RelationshipAllocator.fromPackage(pkg);
    const builder = await SpTreeBuilder.create(pkg, slide, relAlloc);
    const shapeId = builder.getIdAllocator().allocate();
    builder.appendShape(
      buildSolidRoundRect(shapeId, boundsFromPx(10, 10, 40, 40), { r: 10, g: 20, b: 30 }),
    );
    await builder.appendPicture(TINY_PNG, boundsFromPx(60, 10, 20, 20), 'tiny');
    await builder.finalize();

    const outPath = path.join(tmpDir, 'minimal.pptx');
    await writePackage(pkg, outPath);

    await execFileAsync('unzip', ['-t', outPath]);

    const buffer = await fs.readFile(outPath);
    const reopened = await PmlPackage.open(new Blob([buffer]));
    const slides = await (await reopened.presentationPart())!.slideParts();
    expect(slides).toHaveLength(1);

    const entries = (await execFileAsync('unzip', ['-Z1', outPath])).stdout.split('\n').filter(Boolean);
    const xmlParts = entries.filter((e) => e.endsWith('.xml') || e.endsWith('.rels'));
    for (const part of xmlParts) {
      const content = await readZipPart(outPath, part);
      expect(content).not.toContain("NoNamespace='");
    }

    for (const rel of entries.filter((e) => e.endsWith('.rels'))) {
      const content = await readZipPart(outPath, rel);
      const ids = [...content.matchAll(/Id="([^"]+)"/g)].map((m) => m[1]);
      expect(new Set(ids).size).toBe(ids.length);
    }

    const slideRels = await readZipPart(outPath, 'ppt/slides/_rels/slide1.xml.rels');
    expect(slideRels).toContain('../media/image1.png');
    expect(slideRels).toContain('../slideLayouts/slideLayout1.xml');

    const ct = await readZipPart(outPath, '[Content_Types].xml');
    // Images are covered by the png Default, not a redundant per-image Override
    // (canonicalizePackage strips those — real PowerPoint / python-pptx emit none).
    expect(ct).toMatch(/Extension=['"]png['"]/);
    expect(ct).not.toContain('/ppt/media/image1.png');
    expect(ct).toContain('/ppt/slides/slide1.xml');
  });
});
