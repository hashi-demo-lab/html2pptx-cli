import { parseCssColor } from '../../text/textbox.js';

/** Parse a CSS length value to px (supports px only). */
export function parsePx(value: string): number {
  const m = (value || '0').trim().match(/^([\d.]+)px$/);
  return m ? parseFloat(m[1]) : 0;
}

/** Max corner radius across four corners (px). */
export function maxBorderRadiusPx(styles: {
  borderTopLeftRadius: string;
  borderTopRightRadius: string;
  borderBottomLeftRadius: string;
  borderBottomRightRadius: string;
}): number {
  return Math.max(
    parsePx(styles.borderTopLeftRadius),
    parsePx(styles.borderTopRightRadius),
    parsePx(styles.borderBottomLeftRadius),
    parsePx(styles.borderBottomRightRadius),
  );
}

/** CSS border-radius → roundRect adj guide (0–50000). */
export function borderRadiusToCornerAdj(radiusPx: number, widthPx: number, heightPx: number): number {
  const minDim = Math.min(widthPx, heightPx);
  if (minDim <= 0 || radiusPx <= 0) return 0;
  const clamped = Math.min(radiusPx, minDim / 2);
  return Math.round((50000 * clamped) / minDim);
}

const GRADIENT_KEYWORD_ANGLES: Record<string, number> = {
  'to top': 0,
  'to top right': 45,
  'to right top': 45,
  'to right': 90,
  'to bottom right': 135,
  'to right bottom': 135,
  'to bottom': 180,
  'to bottom left': 225,
  'to left bottom': 225,
  'to left': 270,
  'to top left': 315,
  'to left top': 315,
};

export interface ParsedGradientStop {
  /** OOXML position 0–100000 */
  pos: number;
  color: { r: number; g: number; b: number };
}

export interface ParsedLinearGradient {
  angleDeg: number;
  stops: ParsedGradientStop[];
}

/** Parse the first linear-gradient() in a background-image value. */
export function parseLinearGradient(backgroundImage: string): ParsedLinearGradient | null {
  const match = backgroundImage.match(/linear-gradient\(([\s\S]+)\)/);
  if (!match) return null;

  const inner = match[1].trim();
  const parts = splitGradientParts(inner);
  if (parts.length < 2) return null;

  let angleDeg = 180;
  let stopStart = 0;

  const first = parts[0].trim();
  const degMatch = first.match(/^(-?[\d.]+)deg$/);
  if (degMatch) {
    angleDeg = parseFloat(degMatch[1]);
    stopStart = 1;
  } else if (first in GRADIENT_KEYWORD_ANGLES) {
    angleDeg = GRADIENT_KEYWORD_ANGLES[first];
    stopStart = 1;
  }

  const rawStops = parts.slice(stopStart);
  if (rawStops.length < 2) return null;

  const stops: ParsedGradientStop[] = [];
  let prevPos = 0;
  for (let i = 0; i < rawStops.length; i += 1) {
    const stop = parseGradientStop(rawStops[i], i, rawStops.length);
    if (!stop) return null;
    // CSS gradient semantics: a stop whose position is less than a preceding
    // stop is bumped up to the running maximum. This keeps a:gsLst positions
    // non-decreasing (decreasing pos is invalid OOXML).
    stop.pos = Math.max(stop.pos, prevPos);
    prevPos = stop.pos;
    stops.push(stop);
  }

  return { angleDeg, stops };
}

function splitGradientParts(inner: string): string[] {
  const parts: string[] = [];
  let current = '';
  let depth = 0;

  for (let i = 0; i < inner.length; i += 1) {
    const ch = inner[i];
    if (ch === '(') {
      depth += 1;
      current += ch;
    } else if (ch === ')') {
      depth -= 1;
      current += ch;
    } else if (ch === ',' && depth === 0) {
      parts.push(current.trim());
      current = '';
    } else {
      current += ch;
    }
  }

  if (current.trim()) parts.push(current.trim());
  return parts;
}

function parseGradientStop(raw: string, index: number, total: number): ParsedGradientStop | null {
  const pctMatch = raw.match(/^(.*?)\s+([\d.]+)%\s*$/);
  const colorStr = pctMatch ? pctMatch[1].trim() : raw.trim();
  const pct = pctMatch ? parseFloat(pctMatch[2]) : (index / Math.max(1, total - 1)) * 100;

  const { r, g, b } = parseCssColor(colorStr);
  return {
    pos: Math.round(Math.max(0, Math.min(100, pct)) * 1000),
    color: { r, g, b },
  };
}

export interface ParsedBoxShadow {
  offsetX: number;
  offsetY: number;
  blur: number;
  spread: number;
  color: { r: number; g: number; b: number; alpha: number };
}

/** Parse the first box-shadow value (ignores inset). */
export function parseBoxShadow(boxShadow: string): ParsedBoxShadow | null {
  if (!boxShadow || boxShadow === 'none') return null;
  const first = boxShadow.split(',')[0]?.trim();
  if (!first || first.startsWith('inset')) return null;

  const colorMatch = first.match(/(rgba?\([^)]+\)|#[0-9a-fA-F]{3,8}|\w+)/);
  if (!colorMatch) return null;

  const withoutColor = first.replace(colorMatch[0], '').trim();
  const lengths = withoutColor.split(/\s+/).filter(Boolean).map(parsePx);
  if (lengths.length < 2) return null;

  const parsed = parseCssColor(colorMatch[0]);
  return {
    offsetX: lengths[0] ?? 0,
    offsetY: lengths[1] ?? 0,
    blur: lengths[2] ?? 0,
    spread: lengths[3] ?? 0,
    color: parsed,
  };
}
