import { describe, it, expect } from 'vitest';
import { A, P } from 'openxmlsdkts';
import {
  buildTableGraphicFrame,
  mapTableComponent,
  structureFromTableRuns,
} from '../../src/compositor/native-mappers/table.js';
import { boundsFromPx } from '../../src/pptx/sp-tree.js';
import type { TextRun } from '../../src/text/measure.js';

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

  it('pins the no-style/no-grid table style so the default grid is suppressed', () => {
    const frame = buildTableGraphicFrame(
      4,
      boundsFromPx(0, 0, 400, 120),
      { rows: 1, cols: 1, cells: [{ row: 0, col: 0, text: 'A' }] },
    );
    const tbl = frame.element(A.graphic)?.element(A.graphicData)?.element(A.tbl);
    const children = tbl!.elements().map((e) => e.name.localName);
    // tblPr must be the first child of a:tbl (schema order), before tblGrid.
    expect(children[0]).toBe('tblPr');
    const tblPr = tbl!.element(A.tblPr);
    expect(tblPr?.attribute('firstRow')?.value).toBe('0');
    expect(tblPr?.attribute('bandRow')?.value).toBe('0');
    expect(tblPr?.element(A.tableStyleId)?.value).toBe('{2D5ABB26-0587-4C30-8999-92F81FD0307C}');
  });

  it('emits cell margins from CSS padding (+ a top nudge) and pins the typeface', () => {
    const frame = buildTableGraphicFrame(
      4,
      boundsFromPx(0, 0, 400, 120),
      {
        rows: 1,
        cols: 1,
        cells: [{
          row: 0, col: 0, text: 'No tests',
          color: 'rgb(82,82,82)', fontSize: 12, letterSpacing: 0.16,
          fontFamily: '"IBM Plex Sans", Arial', padTop: 7, padLeft: 10, padRight: 10,
        }],
      },
    );
    const tc = frame.element(A.graphic)?.element(A.graphicData)?.element(A.tbl)
      ?.elements().find((e) => e.name.localName === 'tr')
      ?.elements().find((e) => e.name.localName === 'tc');
    const tcPr = tc?.element(A.tcPr);
    expect(Number(tcPr?.attribute('marL')?.value)).toBe(Math.round(10 * 9525));
    expect(Number(tcPr?.attribute('marR')?.value)).toBe(Math.round(10 * 9525));
    // marT = padTop*EMU + nudge; strictly greater than the raw padding EMU.
    expect(Number(tcPr?.attribute('marT')?.value)).toBeGreaterThan(Math.round(7 * 9525));
    const rPr = tc?.element(A.txBody)?.element(A.p)?.element(A.r)?.element(A.rPr);
    expect(rPr?.attribute('spc')?.value).toBe(String(Math.round(0.16 * 75)));
    expect(rPr?.element(A.latin)?.attribute('typeface')?.value).toBe('IBM Plex Sans');
  });

  it('leaves pill cells empty in the a:tbl and emits a deferred centred pill label', () => {
    const result = mapTableComponent({
      spec: {
        id: 'data-table',
        rootSelector: '.data-table',
        bounds: { x: 64, y: 180, w: 1152, h: 320 },
        classes: ['data-table', 'compact'],
        tagName: 'TABLE',
        meta: {
          rows: 1,
          cols: 1,
          cells: [{
            row: 0, col: 0, text: 'Quality',
            pill: { bounds: { x: 1010, y: 210, w: 60, h: 22 }, color: 'rgb(105,41,196)', fontSize: 12, letterSpacing: 0.32 },
          }],
        },
      },
      shapeIdStart: 5,
    });

    // Pill cell body must be empty (no a:r) — the label is drawn over the pill.
    const tc = result.shapes[0].element(A.graphic)?.element(A.graphicData)?.element(A.tbl)
      ?.elements().find((e) => e.name.localName === 'tr')
      ?.elements().find((e) => e.name.localName === 'tc');
    expect(tc?.element(A.txBody)?.element(A.p)?.element(A.r)).toBeNull();

    // A deferred, centre-aligned pill label is emitted in the pill's colour.
    expect(result.deferredTextBoxes).toHaveLength(1);
    const pill = result.deferredTextBoxes![0];
    expect(pill.options.text).toBe('Quality');
    expect(pill.options.align).toBe('center');
    expect(pill.options.color).toEqual({ r: 105, g: 41, b: 196 });
  });

  it('renders a label-only .phase-tag pill as a blue mono label with no background box', () => {
    const result = mapTableComponent({
      spec: {
        id: 'data-table',
        rootSelector: '.data-table',
        bounds: { x: 64, y: 180, w: 1152, h: 320 },
        classes: ['data-table'],
        tagName: 'TABLE',
        meta: {
          rows: 1,
          cols: 1,
          cells: [{
            row: 0, col: 0, text: 'Phase 1',
            // `.phase-tag`: blue mono text, no background of its own.
            pill: {
              bounds: { x: 976, y: 210, w: 48, h: 14 },
              color: 'rgb(15, 98, 254)', fontSize: 11, letterSpacing: 0,
              fontFamily: '"IBM Plex Mono", Menlo, monospace', weight: '600', hasBackground: false,
            },
          }],
        },
      },
      shapeIdStart: 5,
    });

    // The a:tbl cell stays empty — the label is the deferred text box, not a cell run.
    const tc = result.shapes[0].element(A.graphic)?.element(A.graphicData)?.element(A.tbl)
      ?.elements().find((e) => e.name.localName === 'tr')
      ?.elements().find((e) => e.name.localName === 'tc');
    expect(tc?.element(A.txBody)?.element(A.p)?.element(A.r)).toBeNull();

    // One deferred label: blue, mono typeface, bold, centred over its own glyph box.
    expect(result.deferredTextBoxes).toHaveLength(1);
    const label = result.deferredTextBoxes![0];
    expect(label.options.text).toBe('Phase 1');
    expect(label.options.color).toEqual({ r: 15, g: 98, b: 254 });
    expect(label.options.align).toBe('center');
    expect(label.options.typeface).toBe('IBM Plex Mono');
    expect(label.options.bold).toBe(true);

    // `.phase-tag` is hidden before any raster fallback so its label is not doubled.
    expect(result.textExclusions).toContain('.data-table .phase-tag');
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
});
