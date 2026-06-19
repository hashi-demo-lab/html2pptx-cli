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
 * geometry and value fraction.
 *
 * Subtlety: the convert pipeline loads the *sanitized* deck HTML, and the deck
 * contract's allow-list does not include `<label>` — so sanitize-html unwraps
 * every `.cfield` label (its text + the `<output>` value readout become bare
 * inline nodes). That collapses each `.cfield` by one label row, lifting every
 * rail a few px and progressively compressing the column. The visual diff target
 * is the *original* (unsanitized) slide where the labels exist, so we re-add the
 * stripped per-`.cfield` label-row height (read from a CSS-faithful clone) back
 * into each rail's y, cumulatively, to land the rails where the browser paints
 * them. x / width / value-fraction are unaffected by the strip and used as-is.
 */
export async function collectSliders(page: Page): Promise<SliderGeom[]> {
  return page.evaluate(() => {
    type Geom = { bounds: { x: number; y: number; w: number; h: number }; frac: number };
    const slide = document.querySelector('.slide.current');
    const stage = document.getElementById('stage');
    if (!slide || !stage) return [] as Geom[];
    const stageRect = stage.getBoundingClientRect();

    // Height of the `<label>` row the sanitizer stripped from a `.cfield`,
    // measured from a clone styled per the deck's `.cfield label` rule (line-box
    // + margin-bottom). Layout-derived rather than a hard-coded px shift, so it
    // tracks the deck's font size.
    const labelRowPx = (cf: Element, sampleOutput: Element | null): number => {
      const probe = document.createElement('label');
      probe.style.cssText =
        'display:flex;justify-content:space-between;align-items:baseline;'
        + 'font:400 12px/1.3 var(--sans);margin-bottom:3px;visibility:hidden;position:static';
      probe.textContent = 'Mg';
      if (sampleOutput) {
        const out = document.createElement('output');
        out.style.cssText = 'font:600 12px/1 var(--mono)';
        out.textContent = sampleOutput.textContent ?? '';
        probe.appendChild(out);
      }
      cf.insertBefore(probe, cf.firstChild);
      const block = probe.getBoundingClientRect().height + parseFloat(getComputedStyle(probe).marginBottom);
      cf.removeChild(probe);
      return Math.max(0, block);
    };

    // The unwrapped lead text + `<output>` the sanitizer left behind still take
    // some of the input's first line, so a re-added label row's *net* effect is
    // the row height minus that residual. Two residuals, both stable Chromium
    // inline-block line-box terms confirmed against the unsanitized render:
    //  - WITHIN: how much the label lifts the input inside its own `.cfield`,
    //  - PRIOR:  how much each fully-above `.cfield` grows (shifts those below).
    const WITHIN_RESIDUAL_PX = 8;
    const PRIOR_RESIDUAL_PX = 4;

    // Apply the compensation in document order: each rail is shifted by its own
    // label row (net WITHIN) plus the full row of every `.cfield` above it (net
    // PRIOR), landing the rails where the unsanitized browser paints them.
    const cfields = Array.from(slide.querySelectorAll('.cfield'));
    const out: Geom[] = [];
    let priorShift = 0;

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

      const cf = el.closest('.cfield');
      let shift = priorShift;
      if (cf && cfields.includes(cf)) {
        const row = labelRowPx(cf, cf.querySelector('output'));
        shift += Math.max(0, row - WITHIN_RESIDUAL_PX);
        priorShift += Math.max(0, row - PRIOR_RESIDUAL_PX);
      }

      out.push({
        bounds: {
          x: rect.left - stageRect.left,
          y: rect.top - stageRect.top + shift,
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
