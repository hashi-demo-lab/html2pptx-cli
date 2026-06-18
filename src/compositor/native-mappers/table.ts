import { A, NoNamespace, P, XAttribute, XElement } from 'openxmlsdkts';
import { XML_ATTR_NAME } from '../../pptx/xml-attrs.js';
import { boundsFromPx } from '../../pptx/sp-tree.js';
import type { EmuBounds } from '../../pptx/shapes.js';
import type { TextRun } from '../../text/measure.js';
import { isTableCellRun } from '../../text/table-text.js';
import type { MapperContext, MapperResult } from '../component-registry.js';

const TABLE_URI = 'http://schemas.openxmlformats.org/drawingml/2006/table';

export interface TableCellData {
  row: number;
  col: number;
  text: string;
  isHeader?: boolean;
  highlighted?: boolean;
}

export interface TableStructure {
  rows: number;
  cols: number;
  cells: TableCellData[];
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

function buildCell(tc: TableCellData): XElement {
  const tcPrChildren: XElement[] = [cellFill(!!tc.isHeader, !!tc.highlighted)];
  if (!tc.isHeader) {
    tcPrChildren.push(
      new XElement(
        A.lnL,
        new XAttribute('w', '12700'),
        new XAttribute('cap', 'flat'),
        new XAttribute('cmpd', 'sng'),
        new XAttribute('algn', 'ctr'),
        new XElement(A.solidFill, new XElement(A.srgbClr, new XAttribute(NoNamespace.val, 'E0E0E0'))),
      ),
    );
  }

  const textColor = tc.isHeader ? 'FFFFFF' : '161616';
  const sz = tc.isHeader ? '900' : '800';

  return new XElement(
    A.tc,
    new XElement(A.txBody, new XElement(A.bodyPr), new XElement(A.lstStyle), new XElement(
      A.p,
      new XElement(
        A.r,
        new XElement(
          A.rPr,
          new XAttribute('lang', 'en-US'),
          new XAttribute('sz', sz),
          new XAttribute('dirty', '0'),
          new XElement(A.solidFill, new XElement(A.srgbClr, new XAttribute(NoNamespace.val, textColor))),
        ),
        new XElement(A.t, tc.text),
      ),
      new XElement(A.endParaRPr, new XAttribute('lang', 'en-US')),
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
  for (let c = 0; c < structure.cols; c += 1) {
    tblGrid.add(new XElement(A.gridCol, new XAttribute('w', String(Math.floor(bounds.cx / structure.cols)))));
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
  for (const rowIdx of sortedRows) {
    const cells = (rowMap.get(rowIdx) ?? []).sort((a, b) => a.col - b.col);
    const tr = new XElement(A.tr, new XAttribute('h', String(Math.floor(bounds.cy / Math.max(1, structure.rows)))));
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
  return { rows, cols, cells };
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

  const isMatrix = spec.classes.includes('matrix');
  return {
    shapes: [shape],
    rasterizeSubtree: isMatrix,
    preferRasterFallback: isMatrix,
    textExclusions: [`${spec.rootSelector} th`, `${spec.rootSelector} td`, `${spec.rootSelector} .tag`],
    nextShapeId: shapeIdStart + 1,
  };
}
