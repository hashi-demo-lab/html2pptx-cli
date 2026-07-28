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

/**
 * CSS border-radius → roundRect `adj` guide (0–50000).
 *
 * In the DrawingML `roundRect` preset geometry the corner arc radius is
 * `ss * adj / 100000` where `ss = min(w, h)`. So an `r` px CSS radius maps to
 * `adj = r / min(w,h) * 100000`, capped at 50000 (a full pill, where the radius
 * is half the short side). Using 100000 here — not 50000 — keeps the rendered
 * corner radius equal to the browser's instead of half of it.
 */
export function borderRadiusToCornerAdj(radiusPx: number, widthPx: number, heightPx: number): number {
  const minDim = Math.min(widthPx, heightPx);
  if (minDim <= 0 || radiusPx <= 0) return 0;
  const clamped = Math.min(radiusPx, minDim / 2);
  return Math.round((100000 * clamped) / minDim);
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
  /** CSS stop alpha 0–1 (1 = opaque). */
  alpha: number;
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

/**
 * Split a comma-separated CSS value on top-level commas only, ignoring commas
 * nested inside parentheses (e.g. rgba(0,0,0,.3) / hsla(...) functions).
 */
function splitTopLevelCommas(inner: string): string[] {
  const parts: string[] = [];
  let current = '';
  let depth = 0;

  for (let i = 0; i < inner.length; i += 1) {
    const ch = inner[i];
    if (ch === '(') {
      depth += 1;
      current += ch;
    } else if (ch === ')') {
      depth = Math.max(0, depth - 1);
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

function splitGradientParts(inner: string): string[] {
  return splitTopLevelCommas(inner);
}

function parseGradientStop(raw: string, index: number, total: number): ParsedGradientStop | null {
  // A stop may carry one or two positions (CSS "color a% b%" double-position
  // syntax). Strip a trailing run of "<number>%" tokens, keeping the first as
  // the emitted position so the colour token is isolated for parseCssColor.
  const posMatch = raw.match(/^(.*?)((?:\s+-?[\d.]+%){1,2})\s*$/);
  const colorStr = posMatch ? posMatch[1].trim() : raw.trim();
  const firstPct = posMatch
    ? parseFloat(posMatch[2].trim().split(/\s+/)[0])
    : (index / Math.max(1, total - 1)) * 100;

  const { r, g, b, alpha } = parseCssColor(colorStr);
  return {
    pos: Math.round(Math.max(0, Math.min(100, firstPct)) * 1000),
    color: { r, g, b },
    alpha,
  };
}

export interface ParsedBoxShadow {
  offsetX: number;
  offsetY: number;
  blur: number;
  spread: number;
  color: { r: number; g: number; b: number; alpha: number };
}

export interface ParsedRingShadow {
  widthPx: number;
  color: { r: number; g: number; b: number; alpha: number };
}

/** A length token in a box-shadow layer: an optionally-signed px value (or bare 0). */
const SHADOW_LENGTH_RE = /^-?(?:[\d.]+px|0)$/;

/** Parse a signed px length (or bare 0) to a number; box-shadow spread/offset may be negative. */
function parseShadowLength(token: string): number {
  const m = token.match(/^(-?[\d.]+)px$/);
  return m ? parseFloat(m[1]) : 0;
}

/**
 * Split a single box-shadow layer into whitespace-separated tokens, keeping
 * function-form colors (rgba()/hsla()) intact even when they contain spaces
 * after their internal commas (e.g. "rgba(0, 0, 0, .3)").
 */
function splitShadowTokens(layer: string): string[] {
  const tokens: string[] = [];
  let current = '';
  let depth = 0;

  for (let i = 0; i < layer.length; i += 1) {
    const ch = layer[i];
    if (ch === '(') depth += 1;
    else if (ch === ')') depth = Math.max(0, depth - 1);

    if (/\s/.test(ch) && depth === 0) {
      if (current) {
        tokens.push(current);
        current = '';
      }
    } else {
      current += ch;
    }
  }

  if (current) tokens.push(current);
  return tokens;
}

/** Parse a single (non-inset) box-shadow layer to offsets/blur/spread/color. */
function parseBoxShadowLayer(layer: string): ParsedBoxShadow | null {
  const trimmed = layer.trim();
  if (!trimmed || /(^|\s)inset(\s|$)/.test(trimmed)) return null;

  // Offsets/blur/spread may appear before or after the color. The color is the
  // single token that is not a length; everything else is a length in order.
  const tokens = splitShadowTokens(trimmed);
  const colorToken = tokens.find((t) => !SHADOW_LENGTH_RE.test(t));
  const lengths = tokens.filter((t) => SHADOW_LENGTH_RE.test(t)).map(parseShadowLength);
  if (lengths.length < 2) return null;

  return {
    offsetX: lengths[0] ?? 0,
    offsetY: lengths[1] ?? 0,
    blur: lengths[2] ?? 0,
    spread: lengths[3] ?? 0,
    color: parseCssColor(colorToken ?? ''),
  };
}

/**
 * Parse a box-shadow value into a single outer-shadow layer.
 *
 * Layers are separated on top-level commas only, so colors that contain commas
 * (rgba()/hsla()) are no longer shredded by a naive split. Inset layers are
 * ignored. Of the remaining outer layers, we return the first that produces a
 * visible drop shadow (non-zero offset or blur) — this skips degenerate
 * `0 0 0 Npx` ring layers (common in elevation tokens) that exist only to draw
 * a hairline border. When every layer is degenerate, the first valid layer is
 * returned so single-layer shadows still map.
 */
export function parseBoxShadow(boxShadow: string): ParsedBoxShadow | null {
  if (!boxShadow || boxShadow === 'none') return null;

  const layers = splitTopLevelCommas(boxShadow)
    .map(parseBoxShadowLayer)
    .filter((layer): layer is ParsedBoxShadow => layer !== null);
  if (layers.length === 0) return null;

  const visible = layers.find(
    (layer) => layer.offsetX !== 0 || layer.offsetY !== 0 || layer.blur !== 0,
  );
  return visible ?? layers[0];
}

/**
 * Detect a hairline "ring" layer (`[inset] 0 0 0 Npx color`) in a box-shadow.
 *
 * Elevation tokens draw a card's outline as a spread-only shadow ring instead
 * of a CSS border, and inset rings (`inset 0 0 0 1px accent`) outline accent
 * chips. parseBoxShadow deliberately skips these when picking the drop-shadow
 * layer, and a:outerShdw cannot express them — so every ring-outlined card
 * exported as an edgeless fill and its hairline vanished. The stroke is the
 * PowerPoint-native equivalent: callers map the ring to a:ln on the shape.
 * At hairline widths the inside/outside distinction of an inset ring is
 * invisible, so both forms map to the same centred stroke.
 */
export function parseRingShadow(boxShadow: string): ParsedRingShadow | null {
  if (!boxShadow || boxShadow === 'none') return null;

  for (const layer of splitTopLevelCommas(boxShadow)) {
    const trimmed = layer.trim();
    if (!trimmed) continue;

    const tokens = splitShadowTokens(trimmed).filter((t) => t !== 'inset');
    const colorToken = tokens.find((t) => !SHADOW_LENGTH_RE.test(t));
    const lengths = tokens.filter((t) => SHADOW_LENGTH_RE.test(t)).map(parseShadowLength);
    if (lengths.length < 4) continue;

    const [offsetX, offsetY, blur, spread] = lengths;
    if (offsetX !== 0 || offsetY !== 0 || blur !== 0 || spread <= 0) continue;

    const color = parseCssColor(colorToken ?? '');
    if (color.alpha < 0.02) continue;
    return { widthPx: spread, color };
  }

  return null;
}
