import { describe, it, expect } from 'vitest';
import { A, P } from 'openxmlsdkts';
import {
  buildTableGraphicFrame,
  buildTableTextBoxes,
  mapTableComponent,
  structureFromTableRuns,
} from '../../src/compositor/native-mappers/table.js';
import { boundsFromPx } from '../../src/pptx/sp-tree.js';
import { pxToEmu } from '../../src/coords.js';
import type { TextRun } from '../../src/text/measure.js';

function cellRun(partial: Partial<TextRun> & { t: string; x: number; y: number }): TextRun {
  return {
    w: 100,
    h: 20,
    size: 11,
    weight: '400',
    color: 'rgb(22, 22, 22)',
    align: 'left',
    transform: 'none',
    tag: 'td',
    ...partial,
  };
}

describe('table mapper', () => {
  it('builds p:graphicFrame with a:tbl and cell text', () => {
    const frame = buildTableGraphicFrame(
      4,
      boundsFromPx(100, 200, 600, 180),
      {
        rows: 2,
        cols: 2,
        cells: [
          { row: 0, col: 0, text: 'Gap', isHeader: true },
          { row: 0, col: 1, text: 'Risk', isHeader: true },
          { row: 1, col: 0, text: 'No tests' },
          { row: 1, col: 1, text: 'Critical' },
        ],
      },
      { name: 'Gap table' },
    );

    expect(frame.name).toBe(P.graphicFrame);
    expect(frame.element(P.xfrm)).toBeDefined();
    const graphicData = frame.element(A.graphic)?.element(A.graphicData);
    expect(graphicData?.attribute('uri')?.value).toContain('table');

    const tbl = graphicData?.element(A.tbl);
    expect(tbl).toBeDefined();
    const rows = tbl!.elements().filter((e) => e.name.localName === 'tr');
    expect(rows).toHaveLength(2);

    const firstCellText = rows[0]
      .elements()
      .find((e) => e.name.localName === 'tc')
      ?.element(A.txBody)
      ?.element(A.p)
      ?.element(A.r)
      ?.element(A.t)
      ?.value;
    expect(firstCellText).toBe('Gap');
  });

  it('pads ragged rows to uniform column counts and emits empty rows', () => {
    const frame = buildTableGraphicFrame(
      9,
      boundsFromPx(0, 0, 600, 240),
      {
        rows: 3,
        cols: 3,
        // Row 0 has 3 cells, row 1 has 1 cell (ragged), row 2 has none (empty).
        cells: [
          { row: 0, col: 0, text: 'A' },
          { row: 0, col: 1, text: 'B' },
          { row: 0, col: 2, text: 'C' },
          { row: 1, col: 0, text: 'D' },
        ],
      },
    );

    const tbl = frame.element(A.graphic)?.element(A.graphicData)?.element(A.tbl);
    const gridCols = tbl?.element(A.tblGrid)?.elements().filter((e) => e.name.localName === 'gridCol') ?? [];
    expect(gridCols).toHaveLength(3);

    const rows = tbl!.elements().filter((e) => e.name.localName === 'tr');
    // One a:tr per grid row index, including the empty trailing row.
    expect(rows).toHaveLength(3);
    for (const row of rows) {
      const cells = row.elements().filter((e) => e.name.localName === 'tc');
      expect(cells).toHaveLength(3);
    }
  });

  it('uses proportional column widths and highlight borders from table metadata', () => {
    const frame = buildTableGraphicFrame(
      7,
      boundsFromPx(0, 0, 400, 120),
      {
        rows: 1,
        cols: 2,
        colWidths: [100, 300],
        rowHeights: [24],
        cells: [
          { row: 0, col: 0, text: 'Plain', color: 'rgb(22, 22, 22)', fontSize: 12 },
          { row: 0, col: 1, text: 'Defined', highlighted: true, color: 'rgb(22, 22, 22)', fontSize: 12 },
        ],
      },
    );

    const tbl = frame.element(A.graphic)?.element(A.graphicData)?.element(A.tbl);
    const gridCols = tbl?.element(A.tblGrid)?.elements().filter((e) => e.name.localName === 'gridCol') ?? [];
    expect(Number(gridCols[1].attribute('w')?.value)).toBeGreaterThan(Number(gridCols[0].attribute('w')?.value));

    const highlighted = tbl
      ?.elements()
      .find((e) => e.name.localName === 'tr')
      ?.elements()
      .filter((e) => e.name.localName === 'tc')[1];
    const borderNames = highlighted
      ?.element(A.tcPr)
      ?.elements()
      .map((e) => e.name.localName);
    expect(borderNames?.slice(0, 4)).toEqual(['lnL', 'lnR', 'lnT', 'lnB']);
    expect(borderNames?.[4]).toBe('solidFill');
  });

  it('derives grid structure from measured th/td runs', () => {
    const runs: TextRun[] = [
      { t: 'Pillar', x: 10, y: 10, w: 80, h: 20, size: 12, weight: '600', color: 'rgb(255,255,255)', align: 'left', transform: 'none', tag: 'th' },
      { t: 'Score', x: 100, y: 10, w: 40, h: 20, size: 12, weight: '600', color: 'rgb(255,255,255)', align: 'left', transform: 'none', tag: 'th' },
      { t: 'Automation', x: 10, y: 40, w: 80, h: 20, size: 11, weight: '400', color: 'rgb(22,22,22)', align: 'left', transform: 'none', tag: 'td' },
      { t: '2.5', x: 100, y: 40, w: 40, h: 20, size: 11, weight: '400', color: 'rgb(22,22,22)', align: 'left', transform: 'none', tag: 'td' },
    ];

    const structure = structureFromTableRuns(runs);
    expect(structure).toEqual({
      rows: 2,
      cols: 2,
      cells: [
        { row: 0, col: 0, text: 'Pillar', isHeader: true, highlighted: false },
        { row: 0, col: 1, text: 'Score', isHeader: true, highlighted: false },
        { row: 1, col: 0, text: 'Automation', isHeader: false, highlighted: false },
        { row: 1, col: 1, text: '2.5', isHeader: false, highlighted: false },
      ],
    });
  });

  it('emits native stub for data-table and flags matrix for raster fallback', () => {
    const dataResult = mapTableComponent({
      spec: {
        id: 'data-table',
        rootSelector: '.data-table',
        bounds: { x: 64, y: 180, w: 1152, h: 320 },
        classes: ['data-table', 'compact'],
        tagName: 'TABLE',
        meta: {
          rows: 1,
          cols: 2,
          cells: [
            { row: 0, col: 0, text: 'Gap', isHeader: true },
            { row: 0, col: 1, text: 'Priority', isHeader: true },
          ],
        },
      },
      shapeIdStart: 5,
    });
    expect(dataResult.shapes).toHaveLength(1);
    expect(dataResult.preferRasterFallback).toBeFalsy();

    const matrixResult = mapTableComponent({
      spec: {
        id: 'matrix-table',
        rootSelector: '.data-table.matrix',
        bounds: { x: 64, y: 180, w: 1152, h: 360 },
        classes: ['data-table', 'matrix'],
        tagName: 'TABLE',
        meta: {
          rows: 1,
          cols: 2,
          cells: [
            { row: 0, col: 0, text: 'Automation', isHeader: true },
            { row: 0, col: 1, text: 'Defined', isHeader: false, highlighted: true },
          ],
        },
      },
      shapeIdStart: 6,
    });
    expect(matrixResult.shapes).toHaveLength(1);
    expect(matrixResult.preferRasterFallback).toBeFalsy();
    expect(matrixResult.rasterizeSubtree).toBe(false);
    expect(matrixResult.preserveNativeOnRasterFallback).toBe(true);
    expect(matrixResult.textExclusions).toContain('.data-table.matrix .tag');
  });

  it('falls back to raster when no cell structure is available', () => {
    const result = mapTableComponent({
      spec: {
        id: 'data-table',
        rootSelector: 'table.data-table',
        bounds: { x: 0, y: 0, w: 400, h: 200 },
        classes: ['data-table'],
        tagName: 'TABLE',
      },
      shapeIdStart: 2,
    });
    expect(result.shapes).toHaveLength(0);
    expect(result.rasterizeSubtree).toBe(true);
    expect(result.preferRasterFallback).toBe(true);
  });

  it('buildTableTextBoxes places one editable text box per measured cell run at its bounds', () => {
    const runs: TextRun[] = [
      cellRun({ t: 'Header', x: 10, y: 10, w: 80, h: 18, weight: '600', tag: 'th' }),
      cellRun({ t: 'Body cell', x: 10, y: 40, w: 120, h: 36 }),
      cellRun({ t: '', x: 200, y: 40, w: 40, h: 36 }), // empty cell — skipped
    ];

    const { shapes, nextShapeId } = buildTableTextBoxes(50, runs);
    // Empty-text run is skipped.
    expect(shapes).toHaveLength(2);
    expect(nextShapeId).toBe(52);

    for (const sp of shapes) {
      expect(sp.name).toBe(P.sp);
      // Native, selectable text box (txBox=1) → satisfies the G2 editable gate.
      expect(sp.element(P.nvSpPr)?.element(P.cNvSpPr)?.attribute('txBox')?.value).toBe('1');
      const bodyPr = sp.element(P.txBody)?.element(A.bodyPr);
      // Wrap=square reproduces multi-line cell wrapping (e.g. maturity matrix).
      expect(bodyPr?.attribute('wrap')?.value).toBe('square');
      expect(bodyPr?.attribute('anchor')?.value).toBe('t');
      expect(bodyPr?.attribute('tIns')?.value).toBe('0');
    }

    // First box carries the header text at the run's exact measured position.
    const first = shapes[0];
    expect(first.element(P.txBody)?.element(A.p)?.element(A.r)?.element(A.t)?.value).toBe('Header');
    const off = first.element(P.spPr)?.element(A.xfrm)?.element(A.off);
    expect(Number(off?.attribute('x')?.value)).toBe(pxToEmu(10, 'x'));
    expect(Number(off?.attribute('y')?.value)).toBe(pxToEmu(10, 'y'));
    // Bold weight propagates to the run.
    expect(first.element(P.txBody)?.element(A.p)?.element(A.r)?.element(A.rPr)?.attribute('b')?.value).toBe('1');
  });

  it('mapTableComponent overlays measured cell text and empties a:tbl cells', () => {
    const runs: TextRun[] = [
      cellRun({ t: 'Pillar', x: 64, y: 180, w: 100, h: 20, weight: '600', tag: 'th' }),
      cellRun({ t: 'Score', x: 200, y: 180, w: 60, h: 20, weight: '600', tag: 'th' }),
      cellRun({ t: 'Automation', x: 64, y: 220, w: 100, h: 30 }),
      cellRun({ t: '2.5', x: 200, y: 220, w: 60, h: 30 }),
    ];
    const result = mapTableComponent({
      spec: {
        id: 'data-table',
        rootSelector: '.data-table',
        bounds: { x: 64, y: 180, w: 300, h: 120 },
        classes: ['data-table'],
        tagName: 'TABLE',
        meta: {
          rows: 2,
          cols: 2,
          cells: [
            { row: 0, col: 0, text: 'Pillar', isHeader: true },
            { row: 0, col: 1, text: 'Score', isHeader: true },
            { row: 1, col: 0, text: 'Automation' },
            { row: 1, col: 1, text: '2.5' },
          ],
          runs,
        },
      },
      shapeIdStart: 5,
    });

    // a:tbl frame + one text box per non-empty measured run.
    expect(result.shapes).toHaveLength(1 + runs.length);
    expect(result.nextShapeId).toBe(5 + 1 + runs.length);

    const frame = result.shapes[0];
    expect(frame.name).toBe(P.graphicFrame);
    const tbl = frame.element(A.graphic)?.element(A.graphicData)?.element(A.tbl);
    // Every a:tbl cell is emptied — no a:r glyphs remain inside the table itself.
    const cellRuns = tbl
      ?.elements()
      .filter((e) => e.name.localName === 'tr')
      .flatMap((tr) => tr.elements().filter((e) => e.name.localName === 'tc'))
      .flatMap((tc) => tc.element(A.txBody)?.element(A.p)?.elements() ?? [])
      .filter((e) => e.name.localName === 'r');
    expect(cellRuns).toHaveLength(0);

    // The visible text lives in the overlay text boxes instead.
    const overlayTexts = result.shapes
      .slice(1)
      .map((sp) => sp.element(P.txBody)?.element(A.p)?.element(A.r)?.element(A.t)?.value);
    expect(overlayTexts).toEqual(['Pillar', 'Score', 'Automation', '2.5']);
  });
});
