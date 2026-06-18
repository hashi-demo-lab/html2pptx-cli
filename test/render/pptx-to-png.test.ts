import { describe, it, expect, beforeEach, afterEach } from 'vitest';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { STAGE_HEIGHT_PX, STAGE_WIDTH_PX } from '../../src/coords.js';
import { RelationshipAllocator } from '../../src/pptx/relationships.js';
import { getFirstSlide } from '../../src/pptx/slide.js';
import { boundsFromPx, SpTreeBuilder } from '../../src/pptx/sp-tree.js';
import { buildSolidRoundRect } from '../../src/pptx/shapes.js';
import { openTemplate, writePackage } from '../../src/pptx/template.js';
import { isRendererAvailable, renderPptxToPngs } from '../../src/render/pptx-to-png.js';

const rendererAvailable = await isRendererAvailable();
const RENDERER_SKIP_REASON =
  'Skipping PPTX render integration: LibreOffice (soffice) and Ghostscript (gs) required. ' +
  'macOS: brew install --cask libreoffice && brew install ghostscript';

async function makeOneSlidePptx(dir: string): Promise<string> {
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

  const outPath = path.join(dir, 'one-slide.pptx');
  await writePackage(pkg, outPath);
  return outPath;
}

describe('pptx-to-png renderer', () => {
  let tmpDir: string;

  beforeEach(async () => {
    tmpDir = await fs.mkdtemp(path.join(os.tmpdir(), 'html2pptx-render-'));
  });

  afterEach(async () => {
    await fs.rm(tmpDir, { recursive: true, force: true });
  });

  it('throws descriptive error when soffice is missing', async () => {
    const prev = process.env.HTML2PPTX_SOFFICE;
    process.env.HTML2PPTX_SOFFICE = '/nonexistent/soffice';
    try {
      await expect(renderPptxToPngs('/any.pptx', tmpDir)).rejects.toThrow(/LibreOffice|soffice/i);
    } finally {
      if (prev === undefined) {
        delete process.env.HTML2PPTX_SOFFICE;
      } else {
        process.env.HTML2PPTX_SOFFICE = prev;
      }
    }
  });

  it('rejects disallowed HTML2PPTX_SOFFICE override paths', async () => {
    const prev = process.env.HTML2PPTX_SOFFICE;
    process.env.HTML2PPTX_SOFFICE = '/tmp/evil-binary';
    try {
      await expect(renderPptxToPngs('/any.pptx', tmpDir)).rejects.toThrow(/not an allowed/);
    } finally {
      if (prev === undefined) {
        delete process.env.HTML2PPTX_SOFFICE;
      } else {
        process.env.HTML2PPTX_SOFFICE = prev;
      }
    }
  });

  it('renders a 1-slide PPTX to PNG at ~1280×720', async ({ skip }) => {
    if (!rendererAvailable) skip(RENDERER_SKIP_REASON);
    const pptxPath = await makeOneSlidePptx(tmpDir);
    const pngPaths = await renderPptxToPngs(pptxPath, tmpDir);

    expect(pngPaths).toHaveLength(1);
    const buf = await fs.readFile(pngPaths[0]);
    const width = buf.readUInt32BE(16);
    const height = buf.readUInt32BE(20);
    expect(width).toBe(STAGE_WIDTH_PX);
    expect(height).toBe(STAGE_HEIGHT_PX);
  });
});
