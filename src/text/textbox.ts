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
  const raw = (color || '').trim();
  const hex = raw.match(/^#([0-9a-f]{3}|[0-9a-f]{6})$/i);
  if (hex) {
    const value = hex[1];
    const expanded = value.length === 3
      ? value.split('').map((ch) => `${ch}${ch}`).join('')
      : value;
    return {
      r: parseInt(expanded.slice(0, 2), 16),
      g: parseInt(expanded.slice(2, 4), 16),
      b: parseInt(expanded.slice(4, 6), 16),
      alpha: 1,
    };
  }

  const hsl = raw.match(/hsla?\(([^)]+)\)/i);
  if (hsl) {
    const parts = hsl[1].split(',').map((v) => v.trim());
    const h = parseFloat(parts[0] ?? '0');
    const s = parseFloat((parts[1] ?? '0').replace('%', '')) / 100;
    const l = parseFloat((parts[2] ?? '0').replace('%', '')) / 100;
    const alpha = parts.length >= 4 ? parseFloat(parts[3] ?? '1') : 1;
    const c = (1 - Math.abs(2 * l - 1)) * s;
    const hp = ((((h % 360) + 360) % 360) / 60);
    const x = c * (1 - Math.abs((hp % 2) - 1));
    const [rp, gp, bp] = hp < 1
      ? [c, x, 0]
      : hp < 2
        ? [x, c, 0]
        : hp < 3
          ? [0, c, x]
          : hp < 4
            ? [0, x, c]
            : hp < 5
              ? [x, 0, c]
              : [c, 0, x];
    const m = l - c / 2;
    return {
      r: Math.round((rp + m) * 255),
      g: Math.round((gp + m) * 255),
      b: Math.round((bp + m) * 255),
      alpha,
    };
  }

  const m = raw.match(/rgba?\(([^)]+)\)/);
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

/** Parse computed CSS letter-spacing ('normal' or '0.32px') to px; undefined when none. */
export function parseLetterSpacingPx(letterSpacing: string | undefined): number | undefined {
  if (!letterSpacing || letterSpacing === 'normal') return undefined;
  const px = parseFloat(letterSpacing);
  return Number.isFinite(px) && px !== 0 ? px : undefined;
}

export function firstFontFamily(fontFamily: string | undefined): string | undefined {
  const first = fontFamily?.split(',')[0]?.trim();
  if (!first) return undefined;
  return first.replace(/^["']|["']$/g, '');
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

/**
 * A measured box this much taller than its font size spans multiple text lines,
 * so the run was wrapped in the browser and must wrap in PowerPoint too. The
 * default wrap="none" renders such runs on one overflowing line (e.g. the
 * Module Authoring before/after bullets bleeding across the column and off the
 * slide). A single line of body text — even in a padded label — stays well
 * under 2× its font size, so single-line runs keep wrap="none" untouched.
 */
const MULTILINE_HEIGHT_RATIO = 2;

export function isMultilineRun(run: TextRun): boolean {
  return run.size > 0 && run.h >= run.size * MULTILINE_HEIGHT_RATIO;
}

export function textRunToOptions(run: TextRun): TextBoxOptions {
  const { r, g, b } = parseCssColor(run.color);
  return {
    text: formatTextRunContent(run),
    fontSizePx: run.size,
    color: { r, g, b },
    bold: parseInt(run.weight, 10) >= 600,
    align: run.align,
    letterSpacingPx: parseLetterSpacingPx(run.letterSpacing),
    typeface: firstFontFamily(run.fontFamily),
    name: run.tag ? `Text ${run.tag}` : undefined,
    wrap: isMultilineRun(run),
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
