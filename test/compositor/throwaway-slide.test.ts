import { describe, it, expect, beforeEach, afterEach } from 'vitest';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { execFile } from 'node:child_process';
import { promisify } from 'node:util';
import { P, PmlPackage } from 'openxmlsdkts';
import { mapTableComponent } from '../../src/compositor/native-mappers/table.js';
import { buildSolidRoundRect } from '../../src/pptx/shapes.js';
import { boundsFromPx } from '../../src/pptx/sp-tree.js';
import { writeThrowawaySlide } from '../../src/pptx/throwaway-slide.js';

const execFileAsync = promisify(execFile);

async function reopenPptx(filePath: string): Promise<PmlPackage> {
  const buffer = await fs.readFile(filePath);
  return PmlPackage.open(new Blob([buffer]));
}

describe('writeThrowawaySlide', () => {
  let tmpDir: string;

  beforeEach(async () => {
    tmpDir = await fs.mkdtemp(path.join(os.tmpdir(), 'html2pptx-throwaway-'));
  });

  afterEach(async () => {
    await fs.rm(tmpDir, { recursive: true, force: true });
  });

  it('writes a valid single-shape throwaway deck', async () => {
    const outPath = path.join(tmpDir, 'shape.pptx');
    const shape = buildSolidRoundRect(
      2,
      boundsFromPx(10, 20, 100, 80),
      { r: 255, g: 0, b: 0 },
    );
    await writeThrowawaySlide(shape, outPath);

    await expect(reopenPptx(outPath)).resolves.toBeDefined();

    const pkg = await reopenPptx(outPath);
    const slide = (await (await pkg.presentationPart())!.slideParts())[0];
    const spTree = (await slide.getXDocument()).root!.element(P.cSld)!.element(P.spTree)!;
    const shapes = spTree.elements(P.sp);
    expect(shapes).toHaveLength(1);
  });

  it('writes a valid throwaway deck with graphicFrame table fragment', async () => {
    const tableResult = mapTableComponent({
      spec: {
        id: 'data-table',
        rootSelector: 'table.data-table',
        bounds: { x: 64, y: 180, w: 400, h: 200 },
        classes: ['data-table'],
        tagName: 'TABLE',
        meta: {
          rows: 1,
          cols: 2,
          cells: [
            { row: 0, col: 0, text: 'Gap', isHeader: true },
            { row: 0, col: 1, text: 'Risk', isHeader: true },
          ],
        },
      },
      shapeIdStart: 2,
    });

    const outPath = path.join(tmpDir, 'table.pptx');
    await writeThrowawaySlide(tableResult.shapes[0], outPath);

    await expect(reopenPptx(outPath)).resolves.toBeDefined();
    await execFileAsync('unzip', ['-t', outPath]);

    const { stdout } = await execFileAsync('unzip', ['-p', outPath, 'ppt/slides/slide1.xml']);
    expect(stdout).not.toContain('NoNamespace=');
    expect(stdout).toMatch(/name=['"]Data table['"]/);
  });

  it('does not duplicate cNvPr ids in spTree', async () => {
    const outPath = path.join(tmpDir, 'multi.pptx');
    const shape = buildSolidRoundRect(
      2,
      boundsFromPx(0, 0, 50, 50),
      { r: 0, g: 0, b: 255 },
    );
    await writeThrowawaySlide(shape, outPath);

    const { stdout } = await execFileAsync('unzip', ['-p', outPath, 'ppt/slides/slide1.xml']);
    const ids = [...stdout.matchAll(/\bid=['"](\d+)['"]/g)].map((m) => m[1]);
    expect(ids.length).toBeGreaterThan(0);
    expect(new Set(ids).size).toBe(ids.length);
  });
});
