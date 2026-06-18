import { A, NoNamespace, P, XAttribute, XElement } from 'openxmlsdkts';
import { pxToFontSz } from '../../coords.js';
import { XML_ATTR_NAME } from '../../pptx/xml-attrs.js';
import { boundsFromPx } from '../../pptx/sp-tree.js';
import type { EmuBounds } from '../../pptx/shapes.js';
import type { TextRun } from '../../text/measure.js';
import { isTableCellRun } from '../../text/table-text.js';
import { parseCssColor } from '../../text/textbox.js';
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

function xfrm(bounds: EmuBounds): XElement {
  return new XElement(
    A.xfrm,
    new XElement(A.off, new XAttribute('x', String(bounds.x)), new XAttribute('y', String(bounds.y))),
    new XElement(A.ext, new XAttribute('cx', String(bounds.cx)), new XAttribute('cy', String(bounds.cy))),
  );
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
  const tcPrChildren: XElement[] = [cellFill(!!tc.isHeader, !!tc.highlighted)];
  if (tc.highlighted) {
    tcPrChildren.push(
      borderLine(A.lnL, '0F62FE', '19050'),
      borderLine(A.lnR, '0F62FE', '19050'),
      borderLine(A.lnT, '0F62FE', '19050'),
      borderLine(A.lnB, '0F62FE', '19050'),
    );
  } else if (!tc.isHeader) {
    tcPrChildren.push(
      borderLine(A.lnB, 'E0E0E0'),
    );
  }

  const textColor = tc.isHeader ? 'FFFFFF' : cssColorToHex(tc.color, '161616');
  const sz = String(pxToFontSz(tc.fontSize ?? (tc.isHeader ? 12 : 11)));
  const pPrAttrs = [];
  const align = paragraphAlign(tc.align);
  if (align) pPrAttrs.push(new XAttribute('algn', align));
  const paragraphChildren: XElement[] = [];
  if (pPrAttrs.length > 0) {
    paragraphChildren.push(new XElement(A.pPr, ...pPrAttrs));
  }
  paragraphChildren.push(
    new XElement(
      A.r,
      new XElement(
        A.rPr,
        new XAttribute('lang', 'en-US'),
        new XAttribute('sz', sz),
        new XAttribute('dirty', '0'),
        ...(parseInt(tc.weight ?? '400', 10) >= 600 ? [new XAttribute('b', '1')] : []),
        new XElement(A.solidFill, new XElement(A.srgbClr, new XAttribute(NoNamespace.val, textColor))),
      ),
      new XElement(A.t, formatCellText(tc)),
    ),
    new XElement(A.endParaRPr, new XAttribute('lang', 'en-US')),
  );

  return new XElement(
    A.tc,
    new XElement(A.txBody, new XElement(A.bodyPr, new XAttribute('anchor', 't')), new XElement(A.lstStyle), new XElement(
      A.p,
      ...paragraphChildren,
    )),
    new XElement(A.tcPr, ...tcPrChildren),
  );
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

  const rowMap = new Map<number, TableCellData[]>();
  for (const cell of structure.cells) {
    const row = rowMap.get(cell.row) ?? [];
    row.push(cell);
    rowMap.set(cell.row, row);
  }

  const tbl = new XElement(A.tbl);
  tbl.add(tblGrid);

  const sortedRows = [...rowMap.keys()].sort((a, b) => a - b);
  const rowHeights = structure.rowHeights?.length === structure.rows ? structure.rowHeights : undefined;
  const totalRowHeight = rowHeights?.reduce((sum, height) => sum + height, 0) ?? 0;
  for (const rowIdx of sortedRows) {
    const cells = (rowMap.get(rowIdx) ?? []).sort((a, b) => a.col - b.col);
    const rowHeight = rowHeights && totalRowHeight > 0
      ? Math.floor(bounds.cy * (rowHeights[rowIdx] / totalRowHeight))
      : Math.floor(bounds.cy / Math.max(1, structure.rows));
    const tr = new XElement(A.tr, new XAttribute('h', String(rowHeight)));
    for (const cell of cells) {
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
      new XElement(P.cNvGraphicFramePr, new XAttribute('noGrp', '1')),
      new XElement(P.nvPr),
    ),
    xfrm(bounds),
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

  return {
    shapes: [shape],
    rasterizeSubtree: false,
    preserveNativeOnRasterFallback: true,
    textExclusions: [`${spec.rootSelector} th`, `${spec.rootSelector} td`, `${spec.rootSelector} .tag`],
    nextShapeId: shapeIdStart + 1,
  };
}
