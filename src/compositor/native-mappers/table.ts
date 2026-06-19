import { A, NoNamespace, P, XAttribute, XElement } from 'openxmlsdkts';
import { pxToFontSz } from '../../coords.js';
import { XML_ATTR_NAME } from '../../pptx/xml-attrs.js';
import { boundsFromPx } from '../../pptx/sp-tree.js';
import type { TextBoxOptions } from '../../pptx/sp-tree.js';
import { graphicFrameXfrm } from '../../pptx/shapes.js';
import type { EmuBounds } from '../../pptx/shapes.js';
import type { TextRun } from '../../text/measure.js';
import { isTableCellRun } from '../../text/table-text.js';
import { firstFontFamily, parseCssColor } from '../../text/textbox.js';
import type { MapperContext, MapperResult } from '../component-registry.js';

const TABLE_URI = 'http://schemas.openxmlformats.org/drawingml/2006/table';

export interface PillData {
  /** Slide-relative px bounds of the pill span itself. */
  bounds: { x: number; y: number; w: number; h: number };
  color: string;
  fontSize: number;
  letterSpacing: number;
  /** Computed CSS font-family of the pill label; first family → label typeface. */
  fontFamily?: string;
  /** Computed CSS font-weight of the pill label (>=600 → bold run). */
  weight?: string;
  /**
   * Whether the pill paints its own background box. `.tag` pills do (the tag
   * mapper emits a roundRect under the label); `.phase-tag` is label-only, so
   * its standalone spec is skipped and only this label is drawn.
   */
  hasBackground?: boolean;
}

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
  /** CSS letter-spacing in px on the cell (emitted as a:rPr@spc). */
  letterSpacing?: number;
  /** Computed CSS font-family list; first family → a:latin@typeface. */
  fontFamily?: string;
  /** Computed CSS cell padding (px) → a:tcPr cell margins. */
  padTop?: number;
  padLeft?: number;
  padRight?: number;
  /** Computed CSS line-height (px). */
  lineHeight?: number;
  /** When set, the cell's text is a `.tag` pill drawn centred over its own box. */
  pill?: PillData;
}

const EMU_PER_PX = 9525;
/**
 * LibreOffice places the first text line a touch higher than the CSS box; this
 * vertical nudge (≈0.67px) on marT lands single-line cell text on the browser
 * baseline. Empirically tuned against slide 16 (padTop 7px → marT 73000).
 */
const CELL_MARGIN_TOP_NUDGE_EMU = 6350;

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

function buildCell(tc: TableCellData): XElement {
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
  // Pill cells: the label is drawn as a centred text box over the pill's own box
  // (pillTextBox) so it sits inside the native pill background. Drawing it here
  // too would ghost a top-left, wrong-coloured copy of the label.
  if (!tc.pill) {
    const rPrChildren: Array<XAttribute | XElement> = [
      new XAttribute('lang', 'en-US'),
      new XAttribute('sz', sz),
      new XAttribute('dirty', '0'),
    ];
    if (parseInt(tc.weight ?? '400', 10) >= 600) rPrChildren.push(new XAttribute('b', '1'));
    // CSS letter-spacing on .data-table cells widens runs; omitting it narrows
    // every cell's text and drifts it left, ghosting long rows. Emit as @spc.
    if (tc.letterSpacing) {
      rPrChildren.push(new XAttribute('spc', String(Math.round(tc.letterSpacing * 75))));
    }
    rPrChildren.push(
      new XElement(A.solidFill, new XElement(A.srgbClr, new XAttribute(NoNamespace.val, textColor))),
    );
    // Without an explicit typeface the a:tbl falls back to a narrower default
    // font (≈9% short over a long line), the dominant single-line ghost. Pin
    // the cell's real family so glyph widths match the browser, like U4 text.
    const typeface = firstFontFamily(tc.fontFamily);
    if (typeface) {
      rPrChildren.push(new XElement(A.latin, new XAttribute(NoNamespace.typeface, typeface)));
    }
    paragraphChildren.push(
      new XElement(
        A.r,
        new XElement(A.rPr, ...rPrChildren),
        new XElement(A.t, formatCellText(tc)),
      ),
    );
  }
  paragraphChildren.push(new XElement(A.endParaRPr, new XAttribute('lang', 'en-US')));

  // Cell insets live on a:tcPr (marL/T/R/B) — LibreOffice ignores a:bodyPr
  // insets inside a:tbl. Derive them from the cell's real CSS padding so the
  // text starts where the browser does and wraps at the same width (matters for
  // multi-line matrix cells). marT gets a small nudge for LibreOffice's higher
  // first-line placement, which otherwise ghosts every row ~2px high.
  const tcPrAttrs = (tc.padTop !== undefined)
    ? [
      new XAttribute('marL', String(Math.round((tc.padLeft ?? 0) * EMU_PER_PX))),
      new XAttribute('marR', String(Math.round((tc.padRight ?? 0) * EMU_PER_PX))),
      new XAttribute('marT', String(Math.round(tc.padTop * EMU_PER_PX) + CELL_MARGIN_TOP_NUDGE_EMU)),
      new XAttribute('marB', '0'),
    ]
    : [];

  return new XElement(
    A.tc,
    new XElement(
      A.txBody,
      new XElement(A.bodyPr, new XAttribute('anchor', 't')),
      new XElement(A.lstStyle),
      new XElement(A.p, ...paragraphChildren),
    ),
    new XElement(A.tcPr, ...tcPrAttrs, ...tcPrChildren),
  );
}

/**
 * A pill cell's label as a deferred text box over the pill's text box. The
 * background roundRect is emitted by the tag mapper; routing the label through
 * the deferred-text band keeps it painting above that roundRect (top-anchored,
 * matching the U4 freestanding-run model) instead of being hidden behind it.
 */
export function pillTextBox(tc: TableCellData): { bounds: EmuBounds; options: TextBoxOptions } {
  const pill = tc.pill!;
  const { r, g, b } = parseCssColor(pill.color);
  // Label-only pills (`.phase-tag`) are blue mono text; pinning the pill's real
  // family keeps glyph widths matching the browser (and the mono look), exactly
  // like cell body text does for the a:tbl runs.
  const typeface = firstFontFamily(pill.fontFamily);
  return {
    bounds: boundsFromPx(pill.bounds.x, pill.bounds.y, pill.bounds.w, pill.bounds.h),
    options: {
      text: formatCellText(tc),
      fontSizePx: pill.fontSize,
      color: { r, g, b },
      align: 'center',
      letterSpacingPx: pill.letterSpacing || undefined,
      ...(typeface ? { typeface } : {}),
      ...(parseInt(pill.weight ?? '400', 10) >= 600 ? { bold: true } : {}),
      name: `Pill ${formatCellText(tc)}`,
    },
  };
}

/** Build native p:graphicFrame / a:tbl stub for a structured table. */
export function buildTableGraphicFrame(
  shapeId: number,
  bounds: EmuBounds,
  structure: TableStructure,
  options?: { name?: string },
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
  // Without an explicit tblPr, PowerPoint/LibreOffice apply a default table
  // style that paints its own (dark) grid + banding over our cells, ghosting
  // every border. Pin the built-in "No Style, No Grid" style and disable
  // first-row/banding so only our explicit a:tcPr borders render.
  tbl.add(
    new XElement(
      A.tblPr,
      new XAttribute('firstRow', '0'),
      new XAttribute('bandRow', '0'),
      new XElement(A.tableStyleId, '{2D5ABB26-0587-4C30-8999-92F81FD0307C}'),
    ),
  );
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
      tr.add(buildCell(cell));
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

/** Map `.data-table` / `.matrix` — native graphicFrame stub with raster fallback on complex styling. */
export function mapTableComponent(ctx: MapperContext): MapperResult {
  const { spec, shapeIdStart } = ctx;
  const structure =
    structureFromMeta(spec.meta) ??
    (Array.isArray(spec.meta?.runs) ? structureFromTableRuns(spec.meta.runs as TextRun[]) : undefined);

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
  const shape = buildTableGraphicFrame(shapeIdStart, bounds, structure, {
    name: spec.dataName ? `Table ${spec.dataName}` : 'Data table',
  });

  // Body/header text stays in the a:tbl cells (their vertical placement tracks
  // the browser well). Pill labels are the exception: the a:tbl cell is left
  // empty (buildCell) and the label is drawn as a deferred text box over the
  // pill's own box, so it paints above the native pill background.
  const deferredTextBoxes = structure.cells
    .filter((cell) => cell.pill)
    .map((cell) => pillTextBox(cell));

  return {
    shapes: [shape],
    deferredTextBoxes,
    rasterizeSubtree: false,
    preserveNativeOnRasterFallback: true,
    // `.phase-tag` joins `.tag` here: its label is drawn as a deferred text box
    // (pillTextBox), so it must be hidden before any raster fallback capture to
    // avoid a doubled label.
    textExclusions: [
      `${spec.rootSelector} th`,
      `${spec.rootSelector} td`,
      `${spec.rootSelector} .tag`,
      `${spec.rootSelector} .phase-tag`,
    ],
    nextShapeId: shapeIdStart + 1,
  };
}
