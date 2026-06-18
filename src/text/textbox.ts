import { pxToFontSz } from '../coords.js';
import { boundsFromPx, SpTreeBuilder, type TextBoxOptions } from '../pptx/sp-tree.js';
import { MIN_TEXT_ALPHA, type MeasureResult, type TextRun } from './measure.js';
import { partitionTableRuns } from './table-text.js';

export interface ParsedCssColor {
  r: number;
  g: number;
  b: number;
  alpha: number;
}

/** Parse rgb()/rgba() CSS color strings (Pickles export-pptx.mjs toHex/alpha pattern). */
export function parseCssColor(color: string): ParsedCssColor {
  const m = (color || '').match(/rgba?\(([^)]+)\)/);
  if (!m) {
    return { r: 22, g: 22, b: 22, alpha: 1 };
  }
  const parts = m[1].split(',').map((v) => parseFloat(v.trim()));
  return {
    r: Math.round(Math.max(0, Math.min(255, parts[0] ?? 0))),
    g: Math.round(Math.max(0, Math.min(255, parts[1] ?? 0))),
    b: Math.round(Math.max(0, Math.min(255, parts[2] ?? 0))),
    alpha: parts.length >= 4 ? (parts[3] ?? 1) : 1,
  };
}

/** Apply R8 uppercase transform to run text. */
export function formatTextRunContent(run: TextRun): string {
  let text = run.t;
  if (run.transform === 'uppercase') {
    text = text.toUpperCase();
  }
  return text;
}

export function isExportableRun(run: TextRun): boolean {
  return parseCssColor(run.color).alpha >= MIN_TEXT_ALPHA;
}

export function textRunToOptions(run: TextRun): TextBoxOptions {
  const { r, g, b } = parseCssColor(run.color);
  return {
    text: formatTextRunContent(run),
    fontSizePx: run.size,
    color: { r, g, b },
    bold: parseInt(run.weight, 10) >= 600,
    name: run.tag ? `Text ${run.tag}` : undefined,
  };
}

/** Map measured runs to deferred p:sp txBox entries on the slide builder. */
export function appendTextRuns(builder: SpTreeBuilder, result: MeasureResult): void {
  const { freestanding } = partitionTableRuns(result.runs);
  for (const run of freestanding) {
    if (!isExportableRun(run)) continue;
    builder.appendTextBox(boundsFromPx(run.x, run.y, run.w, run.h), textRunToOptions(run));
  }
}

/** Expected PowerPoint sz (hundredths of a point) for a measured run. */
export function expectedFontSz(run: TextRun): number {
  return pxToFontSz(run.size);
}
