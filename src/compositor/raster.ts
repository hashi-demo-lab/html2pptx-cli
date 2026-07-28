import type { Page } from 'playwright';
import { PNG } from 'pngjs';
import {
  applyTextExclusion,
} from '../browser/text-exclusion.js';
import { screenshotClip, type StageCapture } from '../browser/capture.js';
import type { MeasureResult } from '../text/measure.js';
import type { Layer } from './layer.js';

export const RASTER_CAPTURE_SCALE = 2;
const MIN_VISIBLE_ALPHA = 13;

export interface RasterCaptureOptions {
  /** When false, skip applyTextExclusion before capture (text already hidden globally). */
  excludeText?: boolean;
  /** Reuse one full-stage screenshot per slide; invalidated on DOM mutations. */
  stageCapture?: StageCapture;
}

export interface AdaptiveRasterCaptureOptions extends RasterCaptureOptions {
  /** Icon-only / no component text exclusions — retry without text hiding when clip is empty. */
  iconOnly?: boolean;
  /** When clip stays empty and native shapes were emitted, skip raster quietly. */
  nativeCoversVisuals?: boolean;
}

/**
 * Hide component text (kept native and painted as overlay boxes) before raster
 * capture of the surrounding geometry.
 *
 * HTML elements are hidden with `visibility:hidden`, which preserves their layout.
 * SVG `<text>`/`<tspan>` nodes are special: hiding them with visibility:hidden or
 * opacity:0 makes Chromium recompute the SVG's painted viewport for the
 * `preserveAspectRatio` ("xMidYMid meet") centring inside an `overflow:hidden`
 * box, which SHIFTS and rescales the rasterized geometry away from the browser
 * layout. (On the radar chart this enlarges and lowers the pentagon so it collides
 * with the native axis-label boxes.) Zeroing the ink (fill/stroke) instead keeps
 * each glyph fully in layout and paint flow — so the geometry rasterizes exactly
 * as the browser shows it — while the label ink simply disappears.
 */
export async function hideComponentTextForRaster(page: Page, selectors: string[]): Promise<void> {
  if (selectors.length === 0) return;
  await page.evaluate((sels) => {
    for (const sel of sels) {
      document.querySelectorAll(sel).forEach((el) => {
        if (el instanceof SVGTextElement || el instanceof SVGTSpanElement) {
          const style = (el as unknown as SVGElement).style;
          style.fill = 'transparent';
          style.stroke = 'none';
        } else {
          (el as HTMLElement).style.visibility = 'hidden';
        }
      });
    }
  }, selectors);
}

/** Whether a PNG buffer contains pixels that are not fully transparent stage background. */
export function pngHasVisibleContent(
  pngBuffer: Buffer,
  options: { minAlpha?: number; backgroundRgb?: [number, number, number] } = {},
): boolean {
  const minAlpha = options.minAlpha ?? MIN_VISIBLE_ALPHA;
  const [bgR, bgG, bgB] = options.backgroundRgb ?? [255, 255, 255];
  const img = PNG.sync.read(pngBuffer);

  for (let i = 0; i < img.data.length; i += 4) {
    const alpha = img.data[i + 3];
    if (alpha < minAlpha) continue;
    const r = img.data[i];
    const g = img.data[i + 1];
    const b = img.data[i + 2];
    if (r === bgR && g === bgG && b === bgB) continue;
    return true;
  }

  return false;
}

/** Layers whose content is intrinsic (not CSS-painted); see the in-context capture note. */
const REPLACED_LAYER_TAGS = new Set(['img', 'svg', 'canvas', 'video', 'picture']);

async function screenshotLayer(
  page: Page,
  layer: Layer,
  scale: number,
  stageCapture?: StageCapture,
): Promise<Buffer> {
  const clipBounds = {
    x: layer.bounds.x,
    y: layer.bounds.y,
    width: layer.bounds.width,
    height: layer.bounds.height,
  };
  const targetSelector = layer.sourceSelector;
  if (!targetSelector) {
    return screenshotClip(page, clipBounds, { scale }, stageCapture);
  }

  // Replaced elements (img/svg/canvas) are captured IN CONTEXT, not in isolation.
  // The stage-clip screenshot carries no alpha channel, so isolating a
  // transparent image (a white SVG logo on a dark cover) photographs it on the
  // white page and embeds a solid white rectangle. Capturing in context bakes
  // the backdrop pixels into the PNG instead - visually identical to the slide,
  // and the native fill painted beneath is the same colour, so the double-paint
  // is invisible. Text is already hidden by the text-exclusion pass.
  if (REPLACED_LAYER_TAGS.has(layer.tagName ?? '')) {
    return screenshotClip(page, clipBounds, { scale }, stageCapture);
  }

  stageCapture?.invalidate();
  await page.evaluate(({ selector, bounds }) => {
    const target = document.querySelector(selector);
    if (!target) return;

    const stage = document.getElementById('stage');
    if (!stage) return;
    const stageRect = stage.getBoundingClientRect();
    const left = stageRect.left + bounds.x;
    const top = stageRect.top + bounds.y;
    const right = left + bounds.width;
    const bottom = top + bounds.height;
    const restoreAttr = 'data-html2pptx-raster-restore-visibility';

    const overlaps = (el: Element): boolean => {
      const rect = el.getBoundingClientRect();
      return rect.right > left && rect.left < right && rect.bottom > top && rect.top < bottom;
    };

    document
      .querySelectorAll('[data-html2pptx-layer-source], [data-html2pptx-component-id]')
      .forEach((el) => {
        if (el === target) return;
        if (el.contains(target)) return;
        if (!target.contains(el) && !overlaps(el)) return;
        const htmlEl = el as HTMLElement;
        if (htmlEl.hasAttribute(restoreAttr)) return;
        htmlEl.setAttribute(restoreAttr, htmlEl.style.visibility);
        htmlEl.style.visibility = 'hidden';
      });
  }, { selector: targetSelector, bounds: layer.bounds });

  // Flush layout/compositing so Chromium returns the updated frame, not the previous one.
  await page.evaluate(() => { document.getElementById('stage')?.getBoundingClientRect(); });

  try {
    return await screenshotClip(page, clipBounds, { scale }, stageCapture);
  } finally {
    await page.evaluate(() => {
      const restoreAttr = 'data-html2pptx-raster-restore-visibility';
      document.querySelectorAll(`[${restoreAttr}]`).forEach((el) => {
        const htmlEl = el as HTMLElement;
        htmlEl.style.visibility = htmlEl.getAttribute(restoreAttr) ?? '';
        htmlEl.removeAttribute(restoreAttr);
      });
    });
    stageCapture?.invalidate();
  }
}

/**
 * Capture a layer region as PNG with measured text hidden (KTD14) at 2× scale.
 */
export async function captureLayerRaster(
  page: Page,
  layer: Layer,
  measureResult?: MeasureResult,
  options: RasterCaptureOptions = {},
): Promise<Buffer> {
  if (options.excludeText !== false) {
    await applyTextExclusion(page, measureResult);
  }
  return screenshotLayer(page, layer, RASTER_CAPTURE_SCALE, options.stageCapture);
}

/** Capture a 1× browser crop for per-layer diff comparison. */
export async function captureLayerReference(
  page: Page,
  layer: Layer,
  measureResult?: MeasureResult,
  options: RasterCaptureOptions = {},
): Promise<Buffer> {
  if (options.excludeText !== false) {
    await applyTextExclusion(page, measureResult);
  }
  return screenshotLayer(page, layer, 1, options.stageCapture);
}

/**
 * Capture hybrid component raster with empty-clip detection and icon-only fallback.
 * Returns null when native shapes fully cover visuals and the clip has no raster content.
 */
export async function captureLayerRasterAdaptive(
  page: Page,
  layer: Layer,
  measureResult?: MeasureResult,
  options: AdaptiveRasterCaptureOptions = {},
): Promise<Buffer | null> {
  let png = await captureLayerRaster(page, layer, measureResult, options);
  if (pngHasVisibleContent(png)) {
    return png;
  }

  if (options.nativeCoversVisuals) {
    return null;
  }

  throw new Error('Raster clip has no visible pixels after text exclusion');
}
