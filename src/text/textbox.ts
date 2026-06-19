import { pxToFontSz } from '../coords.js';
import { boundsFromPx, SpTreeBuilder, type TextBoxOptions } from '../pptx/sp-tree.js';
import {
  MIN_TEXT_ALPHA,
  normalizeEmittedAlign,
  type MeasureResult,
  type TextRun,
} from './measure.js';
import { partitionTableRuns } from './table-text.js';

export interface ParsedCssColor {
  r: number;
  g: number;
  b: number;
  alpha: number;
}

/** Parse rgb()/rgba() CSS color strings (sample deck export-pptx.mjs toHex/alpha pattern). */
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

/**
 * Horizontal advance calibration for measured single-line body text.
 *
 * Chrome (the measuring engine) lays IBM Plex glyphs slightly WIDER than
 * LibreOffice/PowerPoint render the same OTF at small body sizes, so a measured
 * line paints a touch narrower than its (Chrome-measured) box and drifts left,
 * the drift growing toward the line end — the slide-20 "Module Authoring" ghost,
 * whose body columns are ~86% of that slide's diff. We close the gap by adding a
 * small extra tracking that stretches the rendered line back toward the measured
 * width. The box width already equals the measured width, so this targets the
 * measured run width directly rather than gaming the renderer.
 *
 * The factor is deliberately small: across the deck about half of all body lines
 * already match (ratio ≈ 1.000) while the other half drift ~0.3–0.9%, and no
 * convert-time signal separates the two (same font/size/weight — the difference
 * is renderer-side sub-pixel grid-fitting that varies with page position). A
 * larger factor over-stretches the already-matching lines and nets negative.
 * The value is co-tuned with {@link verticalCorrectionPx}: once the vertical
 * baseline lift removes the per-line downward ghost, less horizontal tracking is
 * needed (the two corrections were partly compensating for one another), and the
 * Σ minimum sits in a flat 0.0014–0.0016 basin — measured at 0.0015 with 25/27
 * slides improved, none worsened, and no band regression; pushing it back to
 * 0.002+ re-introduces over-stretch (Σ up), and 0 (no tracking) is worse still,
 * so the correction still does real work. Headings (> ~18px) are excluded —
 * there LibreOffice renders WIDER, so the drift reverses sign and a positive
 * correction would worsen them.
 */
const ADVANCE_DRIFT_FACTOR = 0.0015;
const ADVANCE_CORRECT_MAX_SIZE_PX = 18;

/**
 * Extra letter-spacing (CSS px) to stretch a measured single-line body run to
 * its Chrome-measured width under LibreOffice/PowerPoint. Proportional to the
 * run's own average glyph advance, so short labels get a sub-pixel nudge while
 * long body lines — where cumulative drift is visible — get the most. Returns 0
 * for wrapped runs (they reflow, so tracking would shift wrap points), headings
 * above the body size band, sub-two-glyph runs, and zero/negative widths.
 */
export function advanceCorrectionPx(run: TextRun): number {
  if (isMultilineRun(run)) return 0;
  if (run.size <= 0 || run.size > ADVANCE_CORRECT_MAX_SIZE_PX) return 0;
  const glyphs = run.t.length;
  if (glyphs < 2 || run.w <= 0) return 0;
  return ADVANCE_DRIFT_FACTOR * (run.w / glyphs);
}

/**
 * Vertical baseline calibration for measured single-line body text.
 *
 * A line-split body run is positioned at its glyph char-rect top (`run.y`) with a
 * box the height of that char-rect, then {@link buildTextBox} anchors the single
 * line `ctr` to undo the browser's half-leading. But at small body sizes the
 * char-rect is a touch SHORTER than the line PowerPoint/LibreOffice lays for the
 * same OTF, so centring drops the painted baseline ~1–1.5px BELOW where the
 * browser paints it — a constant per-line downward ghost measurable across the
 * dense body blocks (slide 20 left column: pptx centroid 1.4px low at 14px).
 *
 * We lift the box by a small size-scaled amount to put the centred line back on
 * the browser baseline. The shift is proportional to font size (the leading gap
 * scales with the em). The factor 0.05 (a 0.7px lift at 14px) sits BELOW the full
 * 1.4px centroid offset on purpose: the diff metric penalises over- and under-
 * correction symmetrically, so a partial lift that never pushes an
 * already-matched line past alignment minimises Σ — the Σ basin is flat across
 * ~0.04–0.06 with 25/27 slides improved and none worsened, while 0.10+ starts
 * over-lifting and 0.12 regresses a band. The 15px gate excludes 16px subtitles
 * (measured offset ~0.3px) and headings, where the offset is near-zero or
 * reverses sign (slide-1 title renders ~0.6px HIGH) so a lift would worsen them;
 * wrapped multi-line runs keep their top anchor and block flow, so they are
 * untouched.
 */
const VERTICAL_DRIFT_FACTOR = 0.05;
const VERTICAL_CORRECT_MAX_SIZE_PX = 15;

/**
 * Upward box shift (CSS px, positive = move up) to seat a measured single-line
 * body run's centred line on the browser baseline. Returns 0 for wrapped runs,
 * headings above the body band, and zero/negative sizes.
 */
export function verticalCorrectionPx(run: TextRun): number {
  if (isMultilineRun(run)) return 0;
  if (run.size <= 0 || run.size > VERTICAL_CORRECT_MAX_SIZE_PX) return 0;
  return VERTICAL_DRIFT_FACTOR * run.size;
}

/**
 * The alignment to emit for a run, preferring the browser-painted alignment
 * (`effectiveAlign`, derived from glyph-ink geometry in {@link measureSlideText})
 * over the computed CSS `text-align`.
 *
 * The CSS `text-align` is `start`/`left` even when the browser centers (flexbox/
 * grid) or right-aligns (numeric columns) the ink inside a wide box, so emitting
 * it verbatim renders those runs left-aligned — the Check-A centering mismatches
 * (table score numbers, flex-centered labels, badge text). We override ONLY on
 * the same positive evidence the rubric flags: `effectiveAlign` is `center` or
 * `right`, meaning {@link deriveEffectiveAlign} saw real slack (box wider than ink
 * by > ALIGN_SLACK_PX) AND the ink sits centered (|inkCenter − boxCenter| <
 * ALIGN_CENTER_TOL_PX) or hugs the right (trailing gap ≤ ALIGN_CENTER_TOL_PX).
 *
 * When `effectiveAlign` is `left` (no slack, or the ink fills/left-hugs its box)
 * or absent (no ink geometry — e.g. SVG <text>), the computed `align` is kept
 * untouched, so genuinely left-aligned runs and runs whose centered ink already
 * fills the box (a centered title) are unchanged. The emitted box is the run's
 * measured content box [x,w] — the same box the browser centers within — so
 * re-centering places the ink where the browser paints it rather than moving it.
 */
export function resolveEmittedAlign(run: TextRun): string {
  if (run.effectiveAlign === 'center' || run.effectiveAlign === 'right') {
    // Only override when it actually differs from the emitted CSS alignment, so
    // we never relabel a run that already agrees (keeps `name`/diff noise down).
    if (normalizeEmittedAlign(run.align) !== run.effectiveAlign) {
      return run.effectiveAlign;
    }
  }
  return run.align;
}

export function textRunToOptions(run: TextRun): TextBoxOptions {
  const { r, g, b } = parseCssColor(run.color);
  const letterSpacingPx = (parseLetterSpacingPx(run.letterSpacing) ?? 0) + advanceCorrectionPx(run);
  return {
    text: formatTextRunContent(run),
    fontSizePx: run.size,
    color: { r, g, b },
    bold: parseInt(run.weight, 10) >= 600,
    align: resolveEmittedAlign(run),
    letterSpacingPx: letterSpacingPx !== 0 ? letterSpacingPx : undefined,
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
    const y = run.y - verticalCorrectionPx(run);
    builder.appendTextBox(boundsFromPx(run.x, y, run.w, run.h), textRunToOptions(run));
  }
}

/** Expected PowerPoint sz (hundredths of a point) for a measured run. */
export function expectedFontSz(run: TextRun): number {
  return pxToFontSz(run.size);
}
