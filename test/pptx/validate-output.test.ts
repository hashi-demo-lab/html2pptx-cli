import { describe, it, expect, beforeEach, afterEach } from 'vitest';
import { execFile } from 'node:child_process';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { promisify } from 'node:util';
import { P } from 'openxmlsdkts';
import { RelationshipAllocator } from '../../src/pptx/relationships.js';
import { addSlide, getFirstSlide } from '../../src/pptx/slide.js';
import { SpTreeBuilder, boundsFromPx } from '../../src/pptx/sp-tree.js';
import { buildSolidRoundRect } from '../../src/pptx/shapes.js';
import { buildTableGraphicFrame, buildTableTextBoxes } from '../../src/compositor/native-mappers/table.js';
import { openTemplate, writePackage } from '../../src/pptx/template.js';
import { validatePptxOutput } from '../../src/pptx/validate-output.js';

const execFileAsync = promisify(execFile);
const TINY_PNG = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAFgwJ/lP2M9wAAAABJRU5ErkJggg==',
  'base64',
);

async function rewriteZip(
  sourcePath: string,
  outputPath: string,
  mutate: (extractDir: string) => Promise<void>,
): Promise<void> {
  const extractDir = path.join(path.dirname(outputPath), `${path.basename(outputPath)}-extract`);
  await fs.mkdir(extractDir, { recursive: true });
  await execFileAsync('unzip', ['-q', sourcePath, '-d', extractDir]);
  await mutate(extractDir);
  // -D: omit directory entries so the rewritten package is OPC-clean (matches
  // what writePackage emits) and exercises the intended validation, not the
  // directory-entry guard.
  await execFileAsync('zip', ['-qrD', outputPath, '.'], { cwd: extractDir });
  await fs.rm(extractDir, { recursive: true, force: true });
}

describe('validatePptxOutput', () => {
  let tmpDir: string;

  beforeEach(async () => {
    tmpDir = await fs.mkdtemp(path.join(os.tmpdir(), 'html2pptx-validate-'));
  });

  afterEach(async () => {
    await fs.rm(tmpDir, { recursive: true, force: true });
  });

  it('accepts a valid one-slide template output', async () => {
    const pkg = await openTemplate();
    const pres = (await pkg.presentationPart())!;
    const slide = await getFirstSlide(pres);
    const relAlloc = await RelationshipAllocator.fromPackage(pkg);
    const builder = await SpTreeBuilder.create(pkg, slide, relAlloc);
    const shapeId = builder.getIdAllocator().allocate();
    builder.appendShape(
      buildSolidRoundRect(shapeId, boundsFromPx(10, 10, 40, 40), { r: 10, g: 20, b: 30 }),
    );
    await builder.finalize();

    const outPath = path.join(tmpDir, 'valid.pptx');
    await writePackage(pkg, outPath);

    const result = await validatePptxOutput(outPath);
    expect(result.ok).toBe(true);

    const { stdout } = await execFileAsync('unzip', ['-p', outPath, 'ppt/slides/slide1.xml']);
    expect(stdout).toContain("name='");
    expect(stdout).not.toContain("NoNamespace='");

    const spTree = (await slide.getXDocument()).root!.element(P.cSld)!.element(P.spTree)!;
    const cNvPr = spTree.elements(P.sp)[0].descendants(P.cNvPr).find((el) => el.name === P.cNvPr);
    expect(cNvPr?.attribute('name')?.value).toBeDefined();
  });

  it('accepts text boxes with typeface, fill, and paragraph alignment', async () => {
    const pkg = await openTemplate();
    const pres = (await pkg.presentationPart())!;
    const slide = await getFirstSlide(pres);
    const relAlloc = await RelationshipAllocator.fromPackage(pkg);
    const builder = await SpTreeBuilder.create(pkg, slide, relAlloc);
    builder.appendTextBox(boundsFromPx(10, 10, 200, 50), {
      text: 'Hello',
      color: { r: 255, g: 0, b: 0 },
      typeface: 'Arial',
      bold: true,
      align: 'center',
    });
    await builder.finalize();

    const outPath = path.join(tmpDir, 'textbox.pptx');
    await writePackage(pkg, outPath);

    const result = await validatePptxOutput(outPath);
    expect(result.ok, result.message).toBe(true);

    const { stdout } = await execFileAsync('unzip', ['-p', outPath, 'ppt/slides/slide1.xml']);
    const solidFillIndex = stdout.indexOf('solidFill');
    const latinIndex = stdout.indexOf('latin');
    expect(solidFillIndex).toBeGreaterThan(-1);
    expect(latinIndex).toBeGreaterThan(solidFillIndex);
  });

  it('accepts native table graphic frames with cell borders and text', async () => {
    const pkg = await openTemplate();
    const pres = (await pkg.presentationPart())!;
    const slide = await getFirstSlide(pres);
    const relAlloc = await RelationshipAllocator.fromPackage(pkg);
    const builder = await SpTreeBuilder.create(pkg, slide, relAlloc);
    builder.appendShape(
      buildTableGraphicFrame(
        builder.getIdAllocator().allocate(),
        boundsFromPx(64, 180, 600, 180),
        {
          rows: 2,
          cols: 2,
          cells: [
            { row: 0, col: 0, text: 'Gap', isHeader: true },
            { row: 0, col: 1, text: 'Risk', isHeader: true },
            { row: 1, col: 0, text: 'No tests' },
            { row: 1, col: 1, text: 'Critical', highlighted: true },
          ],
        },
        { name: 'Gap table' },
      ),
    );
    // Empty-cell a:tbl (fills/borders only) + overlaid editable cell text boxes —
    // the layout produced for tables with measured cell runs.
    builder.appendShape(
      buildTableGraphicFrame(
        builder.getIdAllocator().allocate(),
        boundsFromPx(64, 400, 600, 80),
        {
          rows: 1,
          cols: 2,
          cells: [
            { row: 0, col: 0, text: 'Gap', isHeader: true },
            { row: 0, col: 1, text: 'No tests' },
          ],
        },
        { name: 'Overlay table', emptyCellText: true },
      ),
    );
    for (const sp of buildTableTextBoxes(builder.getIdAllocator().allocate(), [
      { t: 'Gap', x: 64, y: 400, w: 100, h: 20, size: 12, weight: '600', color: 'rgb(244,244,244)', align: 'left', transform: 'none', tag: 'th' },
      { t: 'No tests', x: 200, y: 400, w: 120, h: 20, size: 11, weight: '400', color: 'rgb(22,22,22)', align: 'left', transform: 'none', tag: 'td' },
    ]).shapes) {
      builder.appendShape(sp);
    }
    await builder.finalize();

    const outPath = path.join(tmpDir, 'table.pptx');
    await writePackage(pkg, outPath);

    const result = await validatePptxOutput(outPath);
    expect(result.ok, result.message).toBe(true);
  });

  it('accepts a multi-slide deck with parent-relative layout and media targets', async () => {
    const pkg = await openTemplate();
    const pres = (await pkg.presentationPart())!;
    const relAlloc = await RelationshipAllocator.fromPackage(pkg);
    const slide2 = await addSlide(pkg, pres, relAlloc);
    const builder = await SpTreeBuilder.create(pkg, slide2, relAlloc);
    await builder.appendPicture(TINY_PNG, boundsFromPx(10, 10, 20, 20), 'tiny');
    await builder.finalize();

    const outPath = path.join(tmpDir, 'two-slides.pptx');
    await writePackage(pkg, outPath);

    const result = await validatePptxOutput(outPath);
    expect(result.ok).toBe(true);

    const { stdout } = await execFileAsync('unzip', ['-p', outPath, 'ppt/slides/slide2.xml']);
    expect(stdout).toContain("name='Slide 2'");
    expect(stdout).not.toContain("NoNamespace='");

    const { stdout: rels } = await execFileAsync('unzip', ['-p', outPath, 'ppt/slides/_rels/slide2.xml.rels']);
    expect(rels).toContain("Target='../slideLayouts/slideLayout1.xml'");
    expect(rels).toContain("Target='../media/image1.png'");
  });

  it('rejects a non-zip file', async () => {
    const badPath = path.join(tmpDir, 'bad.pptx');
    await fs.writeFile(badPath, 'not a zip');

    const result = await validatePptxOutput(badPath);
    expect(result.ok).toBe(false);
    expect(result.message).toMatch(/zip integrity|failed to list package parts/i);
  });

  it('rejects output containing invalid NoNamespace attributes', async () => {
    const pkg = await openTemplate();
    const outPath = path.join(tmpDir, 'good.pptx');
    await writePackage(pkg, outPath);

    const badPath = path.join(tmpDir, 'bad-attrs.pptx');
    await rewriteZip(outPath, badPath, async (extractDir) => {
      const slide1 = path.join(extractDir, 'ppt/slides/slide1.xml');
      const slideContent = await fs.readFile(slide1, 'utf8');
      await fs.writeFile(slide1, slideContent.replace(/name=/g, 'NoNamespace='));
    });

    const result = await validatePptxOutput(badPath);
    expect(result.ok).toBe(false);
    expect(result.message).toMatch(/NoNamespace/);
  });

  it('rejects non-canonical namespace serialization (same URI under multiple prefixes)', async () => {
    const pkg = await openTemplate();
    const outPath = path.join(tmpDir, 'good-ns.pptx');
    await writePackage(pkg, outPath);

    const badPath = path.join(tmpDir, 'bad-ns.pptx');
    await rewriteZip(outPath, badPath, async (extractDir) => {
      const slide1 = path.join(extractDir, 'ppt/slides/slide1.xml');
      const content = await fs.readFile(slide1, 'utf8');
      // Re-declare the presentationml namespace under a second prefix — the
      // signature of the generated-prefix explosion (xmlns:p0…xmlns:p119) that
      // passes XSD + LibreOffice yet makes PowerPoint prompt to repair.
      const pml = 'http://schemas.openxmlformats.org/presentationml/2006/main';
      await fs.writeFile(slide1, content.replace('<p:sld', `<p:sld xmlns:p2="${pml}"`));
    });

    const result = await validatePptxOutput(badPath, { xsdValidation: false });
    expect(result.ok).toBe(false);
    expect(result.message).toMatch(/namespace|repair/i);
  });

  it('rejects an internal relationship target that does not exist', async () => {
    const pkg = await openTemplate();
    const pres = (await pkg.presentationPart())!;
    const relAlloc = await RelationshipAllocator.fromPackage(pkg);
    await addSlide(pkg, pres, relAlloc);

    const outPath = path.join(tmpDir, 'good-rels.pptx');
    await writePackage(pkg, outPath);

    const badPath = path.join(tmpDir, 'bad-rels.pptx');
    await rewriteZip(outPath, badPath, async (extractDir) => {
      const relsPath = path.join(extractDir, 'ppt/slides/_rels/slide2.xml.rels');
      const rels = await fs.readFile(relsPath, 'utf8');
      await fs.writeFile(relsPath, rels.replace('../slideLayouts/slideLayout1.xml', './slideLayouts/slideLayout1.xml'));
    });

    const result = await validatePptxOutput(badPath);
    expect(result.ok).toBe(false);
    expect(result.message).toMatch(/relationship target does not exist/);
  });

  it('rejects missing content type overrides for XML parts', async () => {
    const pkg = await openTemplate();
    const outPath = path.join(tmpDir, 'good-content-types.pptx');
    await writePackage(pkg, outPath);

    const badPath = path.join(tmpDir, 'bad-content-types.pptx');
    await rewriteZip(outPath, badPath, async (extractDir) => {
      const contentTypesPath = path.join(extractDir, '[Content_Types].xml');
      const contentTypes = await fs.readFile(contentTypesPath, 'utf8');
      await fs.writeFile(
        contentTypesPath,
        contentTypes.replace(/<Override PartName=['"]\/ppt\/slides\/slide1\.xml['"][^>]*\/>/, ''),
      );
    });

    const result = await validatePptxOutput(badPath);
    expect(result.ok).toBe(false);
    expect(result.message).toMatch(/missing content type Override/);
  });
});
