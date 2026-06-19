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

/**
 * Collect every `input[type=range]` on the current slide with its measured rail
 * geometry and value fraction. `<label>` is allow-listed by the deck contract, so
 * the sanitized DOM matches the browser layout and the input rects are used as-is.
 */
export async function collectSliders(page: Page): Promise<SliderGeom[]> {
  return page.evaluate(() => {
    type Geom = { bounds: { x: number; y: number; w: number; h: number }; frac: number };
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
      out.push({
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
  const radius = THUMB_DIAMETER_PX / 2;
  const shapes: XElement[] = [];
  for (const slider of sliders) {
    const { bounds, frac } = slider;
    const railH = bounds.h; // ~4px (the input element's own height)
    const railY = bounds.y;
    // The thumb travels within [x+r, x+w-r] so it stays inside the track — at
    // frac 0 its centre is inset by one radius, not flush with the rail start.
    // Matching that inset keeps the extreme-value thumbs aligned with the browser.
    const travel = Math.max(0, bounds.w - 2 * radius);
    const thumbCx = bounds.x + radius + frac * travel;
    const thumbCy = bounds.y + bounds.h / 2;
    const fillW = Math.max(0, thumbCx - bounds.x);

    // Grey unfilled track underneath (full width).
    shapes.push(buildRailRect(allocate(), bounds.x, railY, bounds.w, railH, TRACK_GREY, 'Slider track'));
    // Blue accent fill from the start up to the thumb.
    if (fillW > 0) {
      shapes.push(buildRailRect(allocate(), bounds.x, railY, fillW, railH, ACCENT, 'Slider fill'));
    }
    // Blue circular thumb centred on the value position.
    shapes.push(
      buildThumbEllipse(
        allocate(),
        thumbCx - THUMB_DIAMETER_PX / 2,
        thumbCy - THUMB_DIAMETER_PX / 2,
        THUMB_DIAMETER_PX,
        ACCENT,
        'Slider thumb',
      ),
    );
  }
  return shapes;
}
