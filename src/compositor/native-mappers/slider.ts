import type { Page } from 'playwright';
import { A, NoNamespace, P, XAttribute, XElement } from 'openxmlsdkts';
import { rgbToHex, xfrm, type RgbColor } from '../../pptx/shapes.js';
import { boundsFromPx } from '../../pptx/sp-tree.js';
import { XML_ATTR_NAME } from '../../pptx/xml-attrs.js';

/**
 * Geometry of a single `input[type=range]` control on the current slide,
 * measured relative to `#stage` (the same frame component bounds use).
 *
 * `bounds` is the input element rect itself (the rail): a thin 4px-high band the
 * full width of the control. `frac` is the value position along the rail in
 * [0,1], from which the thumb centre is reconstructed.
 */
export interface SliderGeom {
  bounds: { x: number; y: number; w: number; h: number };
  /** (value - min) / (max - min), clamped to [0,1]. */
  frac: number;
  /**
   * Painted geometry read from ::-webkit-slider-runnable-track / -thumb.
   *
   * The control's own box is NOT the rail: a deck may give the input a 16px
   * height for a comfortable hit target while painting a 4px track inside it.
   * Assuming otherwise renders the rail 4x too thick, as a fat blue bar. Thumbs
   * are likewise not always circles - a Carbon-style deck paints a square one.
   */
  trackH?: number;
  trackColor?: string;
  fillColor?: string;
  thumbW?: number;
  thumbH?: number;
  thumbRadiusPx?: number;
}

/**
 * The native range control paints in the author's accent colour. The sample
 * deck sets `accent-color: var(--cds-button-primary)` = #0F62FE; the unfilled
 * remainder of the track is Chromium's default light-grey (#EFEFEF). Both were
 * confirmed by sampling the rendered browser PNG.
 */
const ACCENT: RgbColor = { r: 15, g: 98, b: 254 }; // #0F62FE
const TRACK_GREY: RgbColor = { r: 239, g: 239, b: 239 }; // #EFEFEF

/**
 * Thumb diameter in CSS px. Chromium draws a fixed ~14px circular thumb for an
 * accent-coloured range input regardless of the 4px track height; measured from
 * the rendered deck (thumb spans 14px in both axes).
 */
const THUMB_DIAMETER_PX = 14;

/** Parse an rgb()/rgba() string into an RgbColor, falling back to the accent. */
function parseRgb(css: string): RgbColor {
  const m = /rgba?\(([^)]+)\)/.exec(css);
  if (!m) return ACCENT;
  const p = m[1].split(',').map((v) => parseFloat(v.trim()));
  return { r: Math.round(p[0] ?? 0), g: Math.round(p[1] ?? 0), b: Math.round(p[2] ?? 0) };
}

/**
 * Collect every `input[type=range]` on the current slide with its measured rail
 * geometry and value fraction. `<label>` is allow-listed by the deck contract, so
 * the sanitized DOM matches the browser layout and the input rects are used as-is.
 */
export async function collectSliders(page: Page): Promise<SliderGeom[]> {
  return page.evaluate(() => {
    type Geom = {
      bounds: { x: number; y: number; w: number; h: number };
      frac: number;
      trackH?: number;
      trackColor?: string;
      fillColor?: string;
      thumbW?: number;
      thumbH?: number;
      thumbRadiusPx?: number;
    };
    const slide = document.querySelector('.slide.current');
    const stage = document.getElementById('stage');
    if (!slide || !stage) return [] as Geom[];
    const stageRect = stage.getBoundingClientRect();

    const out: Geom[] = [];
    slide.querySelectorAll('input[type=range]').forEach((el) => {
      const cs = getComputedStyle(el);
      if (cs.display === 'none' || cs.visibility === 'hidden') return;
      const rect = el.getBoundingClientRect();
      if (rect.width < 2 || rect.height < 1) return;
      const input = el as HTMLInputElement;
      const min = parseFloat(input.min);
      const max = parseFloat(input.max);
      const val = parseFloat(input.value);
      const span = max - min;
      let frac = Number.isFinite(span) && span !== 0 ? (val - min) / span : 0;
      if (!Number.isFinite(frac)) frac = 0;
      frac = Math.min(1, Math.max(0, frac));

      // <label> is allow-listed (deck-contract), so the .cfield rows aren't
      // collapsed and the input rect already sits where the browser paints it.
      const track = getComputedStyle(el, '::-webkit-slider-runnable-track');
      const thumb = getComputedStyle(el, '::-webkit-slider-thumb');
      const num = (v: string): number | undefined => {
        const n = parseFloat(v);
        return Number.isFinite(n) && n > 0 ? n : undefined;
      };
      const solid = (v: string): string | undefined =>
        v && v !== 'transparent' && !/rgba\([^)]*,\s*0\s*\)/.test(v) ? v : undefined;

      out.push({
        trackH: num(track.height),
        trackColor: solid(track.backgroundColor),
        fillColor: solid(thumb.backgroundColor),
        thumbW: num(thumb.width),
        thumbH: num(thumb.height),
        thumbRadiusPx: parseFloat(thumb.borderTopLeftRadius) || 0,
        bounds: {
          x: rect.left - stageRect.left,
          y: rect.top - stageRect.top,
          w: rect.width,
          h: rect.height,
        },
        frac,
      });
    });

    return out;
  });
}

/** Build a solid-filled, no-outline rect (the rail track / fill segment). */
function buildRailRect(shapeId: number, pxX: number, pxY: number, pxW: number, pxH: number, fill: RgbColor, name: string): XElement {
  return new XElement(
    P.sp,
    new XElement(
      P.nvSpPr,
      new XElement(P.cNvPr, new XAttribute(NoNamespace.id, String(shapeId)), new XAttribute(XML_ATTR_NAME, name)),
      new XElement(P.cNvSpPr),
      new XElement(P.nvPr),
    ),
    new XElement(
      P.spPr,
      xfrm(boundsFromPx(pxX, pxY, pxW, pxH)),
      new XElement(A.prstGeom, new XAttribute(NoNamespace.prst, 'rect'), new XElement(A.avLst)),
      new XElement(A.solidFill, new XElement(A.srgbClr, new XAttribute(NoNamespace.val, rgbToHex(fill)))),
    ),
  );
}

/** Build a solid-filled, no-outline ellipse (the thumb). */
function buildThumbEllipse(shapeId: number, pxX: number, pxY: number, diameter: number, fill: RgbColor, name: string): XElement {
  return new XElement(
    P.sp,
    new XElement(
      P.nvSpPr,
      new XElement(P.cNvPr, new XAttribute(NoNamespace.id, String(shapeId)), new XAttribute(XML_ATTR_NAME, name)),
      new XElement(P.cNvSpPr),
      new XElement(P.nvPr),
    ),
    new XElement(
      P.spPr,
      xfrm(boundsFromPx(pxX, pxY, diameter, diameter)),
      new XElement(A.prstGeom, new XAttribute(NoNamespace.prst, 'ellipse'), new XElement(A.avLst)),
      new XElement(A.solidFill, new XElement(A.srgbClr, new XAttribute(NoNamespace.val, rgbToHex(fill)))),
    ),
  );
}

/**
 * Build native rail + thumb shapes for each slider. Per control:
 *  - a full-width grey track rect (the unfilled remainder),
 *  - a blue fill rect from the rail start to the thumb centre,
 *  - a blue circular thumb centred on the value fraction.
 *
 * The native `.calc` mapper renders the calculator's card fills and result bars
 * but never these range sub-controls, so they vanished from the slide. Painting
 * them here from the measured rail geometry restores the column.
 */
export function buildSliderShapes(sliders: SliderGeom[], allocate: () => number): XElement[] {
  const shapes: XElement[] = [];
  for (const slider of sliders) {
    const { bounds, frac } = slider;
    // Paint the measured track, centred in the control box - not the control box
    // itself, which is usually taller than the rail it paints.
    const railH = Math.max(1, slider.trackH ?? bounds.h);
    const railY = bounds.y + (bounds.h - railH) / 2;
    const trackFill = slider.trackColor ? parseRgb(slider.trackColor) : TRACK_GREY;
    const accentFill = slider.fillColor ? parseRgb(slider.fillColor) : ACCENT;
    const thumbW = slider.thumbW ?? THUMB_DIAMETER_PX;
    const thumbH = slider.thumbH ?? THUMB_DIAMETER_PX;
    const travel = Math.max(0, bounds.w - thumbW);
    const thumbX = bounds.x + frac * travel;
    const thumbCx = thumbX + thumbW / 2;
    const thumbY = bounds.y + (bounds.h - thumbH) / 2;
    const fillW = Math.max(0, thumbCx - bounds.x);

    shapes.push(buildRailRect(allocate(), bounds.x, railY, bounds.w, railH, trackFill, 'Slider track'));
    if (fillW > 0) {
      shapes.push(buildRailRect(allocate(), bounds.x, railY, fillW, railH, accentFill, 'Slider fill'));
    }
    // A square-ish thumb with no border-radius is a rect, not an ellipse.
    const radius = slider.thumbRadiusPx ?? THUMB_DIAMETER_PX / 2;
    if (radius >= Math.min(thumbW, thumbH) / 2 - 0.5) {
      shapes.push(buildThumbEllipse(allocate(), thumbX, thumbY, Math.min(thumbW, thumbH), accentFill, 'Slider thumb'));
    } else {
      shapes.push(buildRailRect(allocate(), thumbX, thumbY, thumbW, thumbH, accentFill, 'Slider thumb'));
    }
  }
  return shapes;
}
