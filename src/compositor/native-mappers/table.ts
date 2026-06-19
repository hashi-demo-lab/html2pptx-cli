import { A, NoNamespace, P, XAttribute, XElement } from 'openxmlsdkts';
import { pxToFontSz } from '../../coords.js';
import { XML_ATTR_NAME } from '../../pptx/xml-attrs.js';
import { boundsFromPx } from '../../pptx/sp-tree.js';
import { graphicFrameXfrm, rgbToHex } from '../../pptx/shapes.js';
import type { EmuBounds } from '../../pptx/shapes.js';
import type { TextRun } from '../../text/measure.js';
import { isTableCellRun } from '../../text/table-text.js';
import { formatTextRunContent, parseCssColor, parseLetterSpacingPx } from '../../text/textbox.js';
import type { MapperContext, MapperResult } from '../component-registry.js';

const TABLE_URI = 'http://schemas.openxmlformats.org/drawingml/2006/table';

export interface TableCellData {
  row: number;
  col: number;
  text: string;
  isHeader?: boolean;
  highlighted?: boolean;
  fontSize?: number;
  color?: string;
  weight?: string;
  align?: string;
  transform?: string;
}

export interface TableStructure {
  rows: number;
  cols: number;
  cells: TableCellData[];
  colWidths?: number[];
  rowHeights?: number[];
}

function cellFill(isHeader: boolean, highlighted: boolean): XElement {
  if (highlighted) {
    return new XElement(A.solidFill, new XElement(A.srgbClr, new XAttribute(NoNamespace.val, 'EDF5FF')));
  }
  if (isHeader) {
    return new XElement(A.solidFill, new XElement(A.srgbClr, new XAttribute(NoNamespace.val, '161616')));
  }
  return new XElement(A.solidFill, new XElement(A.srgbClr, new XAttribute(NoNamespace.val, 'FFFFFF')));
}

function cssColorToHex(color: string | undefined, fallback: string): string {
  if (!color) return fallback;
  const { r, g, b } = parseCssColor(color);
  const h = (n: number) => n.toString(16).padStart(2, '0').toUpperCase();
  return `${h(r)}${h(g)}${h(b)}`;
}

function formatCellText(tc: TableCellData): string {
  return tc.transform === 'uppercase' ? tc.text.toUpperCase() : tc.text;
}

function paragraphAlign(align?: string): string | undefined {
  if (align === 'center') return 'ctr';
  if (align === 'right' || align === 'end') return 'r';
  if (align === 'justify') return 'just';
  return undefined;
}

function borderLine(name: typeof A.lnL, color: string, width = '12700'): XElement {
  return new XElement(
    name,
    new XAttribute('w', width),
    new XAttribute('cap', 'flat'),
    new XAttribute('cmpd', 'sng'),
    new XAttribute('algn', 'ctr'),
    new XElement(A.solidFill, new XElement(A.srgbClr, new XAttribute(NoNamespace.val, color))),
  );
}

/**
 * Build an `a:tc`. When `emptyText` is set the cell carries fills/borders only and
 * the text is emitted as an overlaid native text box instead (see buildCellTextBox);
 * this avoids LibreOffice re-laying-out a:tbl cell text and the cumulative vertical
 * drift that produces (rows grow past their requested a:tr@h, pushing text down).
 */
function buildCell(tc: TableCellData, emptyText = false): XElement {
  const tcPrChildren: XElement[] = [];
  if (tc.highlighted) {
    tcPrChildren.push(
      borderLine(A.lnL, '0F62FE', '19050'),
      borderLine(A.lnR, '0F62FE', '19050'),
      borderLine(A.lnT, '0F62FE', '19050'),
      borderLine(A.lnB, '0F62FE', '19050'),
    );
  } else if (!tc.isHeader) {
    tcPrChildren.push(borderLine(A.lnB, 'E0E0E0'));
  }
  tcPrChildren.push(cellFill(!!tc.isHeader, !!tc.highlighted));

  const textColor = tc.isHeader ? 'FFFFFF' : cssColorToHex(tc.color, '161616');
  const sz = String(pxToFontSz(tc.fontSize ?? (tc.isHeader ? 12 : 11)));
  const pPrAttrs = [];
  const align = paragraphAlign(tc.align);
  if (align) pPrAttrs.push(new XAttribute('algn', align));
  const paragraphChildren: XElement[] = [];
  if (pPrAttrs.length > 0) {
    paragraphChildren.push(new XElement(A.pPr, ...pPrAttrs));
  }
  const rPrAttrs = (): XAttribute[] => [
    new XAttribute('lang', 'en-US'),
    new XAttribute('sz', sz),
    new XAttribute('dirty', '0'),
    ...(parseInt(tc.weight ?? '400', 10) >= 600 ? [new XAttribute('b', '1')] : []),
  ];
  const fill = (): XElement =>
    new XElement(A.solidFill, new XElement(A.srgbClr, new XAttribute(NoNamespace.val, textColor)));
  if (emptyText) {
    // Keep the run's formatting on endParaRPr so the cell still reports its style,
    // but carry no glyphs — the visible text is the overlaid native text box.
    paragraphChildren.push(new XElement(A.endParaRPr, ...rPrAttrs(), fill()));
  } else {
    paragraphChildren.push(
      new XElement(A.r, new XElement(A.rPr, ...rPrAttrs(), fill()), new XElement(A.t, formatCellText(tc))),
      new XElement(A.endParaRPr, new XAttribute('lang', 'en-US')),
    );
  }

  return new XElement(
    A.tc,
    new XElement(A.txBody, new XElement(A.bodyPr, new XAttribute('anchor', 't')), new XElement(A.lstStyle), new XElement(
      A.p,
      ...paragraphChildren,
    )),
    new XElement(A.tcPr, ...tcPrChildren),
  );
}

/**
 * Build a native `p:sp` text box for one measured table-cell run, positioned at the
 * run's exact measured bounds. Mirrors the browser layout (CSS `vertical-align: top`,
 * cell padding already baked into the run rect) so cell text tracks the browser
 * rather than LibreOffice's a:tbl layout. `wrap=square` reproduces multi-line cell
 * wrapping (e.g. the maturity matrix); insets are zeroed because the run rect is the
 * content box. Text stays a native, selectable run (G2).
 */
function buildCellTextBox(shapeId: number, run: TextRun): XElement {
  const bounds = boundsFromPx(run.x, run.y, run.w, run.h);
  const { r, g, b } = parseCssColor(run.color);
  const sz = String(pxToFontSz(run.size));
  const align = paragraphAlign(run.align);
  const spc = parseLetterSpacingPx(run.letterSpacing);
  const typeface = run.fontFamily?.split(',')[0]?.trim().replace(/^["']|["']$/g, '');

  const rPrAttrs = [
    new XAttribute('lang', 'en-US'),
    new XAttribute('sz', sz),
    new XAttribute('dirty', '0'),
    ...(parseInt(run.weight ?? '400', 10) >= 600 ? [new XAttribute('b', '1')] : []),
    ...(spc ? [new XAttribute('spc', String(Math.round(spc * 75)))] : []),
  ];
  const rPrChildren = [
    new XElement(A.solidFill, new XElement(A.srgbClr, new XAttribute(NoNamespace.val, rgbToHex({ r, g, b })))),
    ...(typeface ? [new XElement(A.latin, new XAttribute(NoNamespace.typeface, typeface))] : []),
  ];
  const paragraphChildren: XElement[] = [];
  if (align) paragraphChildren.push(new XElement(A.pPr, new XAttribute('algn', align)));
  paragraphChildren.push(
    new XElement(A.r, new XElement(A.rPr, ...rPrAttrs, ...rPrChildren), new XElement(A.t, formatTextRunContent(run))),
    new XElement(A.endParaRPr, new XAttribute('lang', 'en-US')),
  );

  return new XElement(
    P.sp,
    new XElement(
      P.nvSpPr,
      new XElement(
        P.cNvPr,
        new XAttribute(NoNamespace.id, String(shapeId)),
        new XAttribute(XML_ATTR_NAME, `Cell ${shapeId}`),
      ),
      new XElement(P.cNvSpPr, new XAttribute(NoNamespace.txBox, '1')),
      new XElement(P.nvPr),
    ),
    new XElement(
      P.spPr,
      new XElement(
        A.xfrm,
        new XElement(A.off, new XAttribute('x', String(bounds.x)), new XAttribute('y', String(bounds.y))),
        new XElement(A.ext, new XAttribute('cx', String(bounds.cx)), new XAttribute('cy', String(bounds.cy))),
      ),
      new XElement(A.prstGeom, new XAttribute(NoNamespace.prst, 'rect'), new XElement(A.avLst)),
      new XElement(A.noFill),
    ),
    new XElement(
      P.txBody,
      new XElement(
        A.bodyPr,
        new XAttribute('wrap', 'square'),
        new XAttribute('rtlCol', '0'),
        new XAttribute('anchor', 't'),
        new XAttribute('lIns', '0'),
        new XAttribute('tIns', '0'),
        new XAttribute('rIns', '0'),
        new XAttribute('bIns', '0'),
      ),
      new XElement(A.lstStyle),
      new XElement(A.p, ...paragraphChildren),
    ),
  );
}

/**
 * Build native p:graphicFrame / a:tbl for a structured table.
 *
 * With `emptyCellText`, cells keep their fills/borders/grid but carry no glyphs —
 * the visible text is emitted separately as overlaid native text boxes positioned
 * at the browser's measured cell coordinates (see buildTableTextBoxes), which avoids
 * LibreOffice's a:tbl row re-layout and the cumulative vertical drift it causes.
 */
export function buildTableGraphicFrame(
  shapeId: number,
  bounds: EmuBounds,
  structure: TableStructure,
  options?: { name?: string; emptyCellText?: boolean },
): XElement {
  const tblGrid = new XElement(A.tblGrid);
  const colWidths = structure.colWidths?.length === structure.cols ? structure.colWidths : undefined;
  const totalColWidth = colWidths?.reduce((sum, width) => sum + width, 0) ?? 0;
  for (let c = 0; c < structure.cols; c += 1) {
    const width = colWidths && totalColWidth > 0
      ? Math.floor(bounds.cx * (colWidths[c] / totalColWidth))
      : Math.floor(bounds.cx / structure.cols);
    tblGrid.add(new XElement(A.gridCol, new XAttribute('w', String(width))));
  }

  // Index cells by (row -> col -> cell) so we can emit a uniform grid: a row for
  // every grid index and exactly `structure.cols` cells per row. Ragged input
  // (missing cells, sparse rows) would otherwise produce an invalid a:tbl.
  const cellGrid = new Map<number, Map<number, TableCellData>>();
  for (const cell of structure.cells) {
    const row = cellGrid.get(cell.row) ?? new Map<number, TableCellData>();
    row.set(cell.col, cell);
    cellGrid.set(cell.row, row);
  }

  const tbl = new XElement(A.tbl);
  tbl.add(tblGrid);

  const rowCount = Math.max(1, structure.rows);
  const rowHeights = structure.rowHeights?.length === structure.rows ? structure.rowHeights : undefined;
  const totalRowHeight = rowHeights?.reduce((sum, height) => sum + height, 0) ?? 0;
  for (let rowIdx = 0; rowIdx < rowCount; rowIdx += 1) {
    const rowCells = cellGrid.get(rowIdx);
    const rowHeight = rowHeights && totalRowHeight > 0
      ? Math.floor(bounds.cy * (rowHeights[rowIdx] / totalRowHeight))
      : Math.floor(bounds.cy / rowCount);
    const tr = new XElement(A.tr, new XAttribute('h', String(rowHeight)));
    for (let colIdx = 0; colIdx < structure.cols; colIdx += 1) {
      const cell = rowCells?.get(colIdx) ?? { row: rowIdx, col: colIdx, text: '' };
      tr.add(buildCell(cell, options?.emptyCellText));
    }
    tbl.add(tr);
  }

  return new XElement(
    P.graphicFrame,
    new XElement(
      P.nvGraphicFramePr,
      new XElement(
        P.cNvPr,
        new XAttribute(NoNamespace.id, String(shapeId)),
        new XAttribute(XML_ATTR_NAME, options?.name ?? `Table ${shapeId}`),
      ),
      new XElement(
        P.cNvGraphicFramePr,
        new XElement(A.graphicFrameLocks, new XAttribute('noGrp', '1')),
      ),
      new XElement(P.nvPr),
    ),
    graphicFrameXfrm(bounds),
    new XElement(
      A.graphic,
      new XElement(
        A.graphicData,
        new XAttribute(NoNamespace.uri, TABLE_URI),
        tbl,
      ),
    ),
  );
}

/** Derive row/col grid from measured table cell runs. */
export function structureFromTableRuns(runs: TextRun[]): TableStructure | undefined {
  const cells = runs.filter(isTableCellRun);
  if (cells.length === 0) return undefined;

  const sorted = [...cells].sort((a, b) => (a.y - b.y) || (a.x - b.x));
  const rowBands: TextRun[][] = [];
  for (const run of sorted) {
    const band = rowBands.find((r) => Math.abs(r[0].y - run.y) < 4);
    if (band) {
      band.push(run);
    } else {
      rowBands.push([run]);
    }
  }

  const tableCells: TableCellData[] = [];
  let maxCols = 0;
  rowBands.forEach((band, rowIdx) => {
    const ordered = [...band].sort((a, b) => a.x - b.x);
    maxCols = Math.max(maxCols, ordered.length);
    ordered.forEach((run, colIdx) => {
      tableCells.push({
        row: rowIdx,
        col: colIdx,
        text: run.t,
        isHeader: run.tag === 'th',
        highlighted: false,
      });
    });
  });

  return { rows: rowBands.length, cols: maxCols, cells: tableCells };
}

function structureFromMeta(meta: Record<string, unknown> | undefined): TableStructure | undefined {
  if (!meta || !Array.isArray(meta.cells)) return undefined;
  const cells = meta.cells as TableCellData[];
  const rows = typeof meta.rows === 'number' ? meta.rows : Math.max(...cells.map((c) => c.row), 0) + 1;
  const cols = typeof meta.cols === 'number' ? meta.cols : Math.max(...cells.map((c) => c.col), 0) + 1;
  const colWidths = Array.isArray(meta.colWidths) ? meta.colWidths as number[] : undefined;
  const rowHeights = Array.isArray(meta.rowHeights) ? meta.rowHeights as number[] : undefined;
  return { rows, cols, cells, colWidths, rowHeights };
}

/**
 * Build overlaid native text boxes for each measured table-cell run, starting at
 * `startShapeId`. Returns the shapes plus the next free shape id. Each box sits at
 * the run's measured browser coordinates so cell text tracks the browser instead of
 * LibreOffice's a:tbl layout.
 */
export function buildTableTextBoxes(
  startShapeId: number,
  runs: TextRun[],
): { shapes: XElement[]; nextShapeId: number } {
  const shapes: XElement[] = [];
  let shapeId = startShapeId;
  for (const run of runs) {
    if (!isTableCellRun(run)) continue;
    if (!run.t) continue;
    shapes.push(buildCellTextBox(shapeId, run));
    shapeId += 1;
  }
  return { shapes, nextShapeId: shapeId };
}

/** Map `.data-table` / `.matrix` — native graphicFrame stub with raster fallback on complex styling. */
export function mapTableComponent(ctx: MapperContext): MapperResult {
  const { spec, shapeIdStart } = ctx;
  const measuredRuns = Array.isArray(spec.meta?.runs) ? (spec.meta.runs as TextRun[]) : [];
  const structure =
    structureFromMeta(spec.meta) ??
    (measuredRuns.length > 0 ? structureFromTableRuns(measuredRuns) : undefined);

  if (!structure || structure.cells.length === 0) {
    return {
      shapes: [],
      rasterizeSubtree: true,
      preferRasterFallback: true,
      textExclusions: [`${spec.rootSelector} th`, `${spec.rootSelector} td`],
      nextShapeId: shapeIdStart,
    };
  }

  const bounds = boundsFromPx(spec.bounds.x, spec.bounds.y, spec.bounds.w, spec.bounds.h);

  // When measured cell runs are available, emit the a:tbl with empty cells (fills,
  // borders and grid only) and place each cell's text as an overlaid native text box
  // at its measured browser position. LibreOffice lays out a:tbl rows itself and grows
  // them past the requested a:tr@h to fit text, which drifts cell text downward
  // cumulatively row-by-row. Positioning text independently removes that drift while
  // keeping every string a native, selectable run (G2).
  const overlayText = measuredRuns.some(isTableCellRun);
  const shape = buildTableGraphicFrame(shapeIdStart, bounds, structure, {
    name: spec.dataName ? `Table ${spec.dataName}` : 'Data table',
    emptyCellText: overlayText,
  });

  const shapes: XElement[] = [shape];
  let nextShapeId = shapeIdStart + 1;
  if (overlayText) {
    const textBoxes = buildTableTextBoxes(nextShapeId, measuredRuns);
    shapes.push(...textBoxes.shapes);
    nextShapeId = textBoxes.nextShapeId;
  }

  return {
    shapes,
    rasterizeSubtree: false,
    preserveNativeOnRasterFallback: true,
    textExclusions: [`${spec.rootSelector} th`, `${spec.rootSelector} td`, `${spec.rootSelector} .tag`],
    nextShapeId,
  };
}
