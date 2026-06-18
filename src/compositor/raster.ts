import type { Page } from 'playwright';
import { PNG } from 'pngjs';
import {
  applyTextExclusion,
  clipHasVisibleContent,
  revertTextExclusion,
} from '../browser/text-exclusion.js';
import { screenshotClip } from '../browser/capture.js';
import type { MeasureResult } from '../text/measure.js';
import type { Layer } from './layer.js';

export const RASTER_CAPTURE_SCALE = 2;
const MIN_VISIBLE_ALPHA = 13;

export interface RasterCaptureOptions {
  /** When false, skip applyTextExclusion before capture (text already hidden globally). */
  excludeText?: boolean;
}

export interface AdaptiveRasterCaptureOptions extends RasterCaptureOptions {
  /** Icon-only / no component text exclusions — retry without text hiding when clip is empty. */
  iconOnly?: boolean;
  /** When clip stays empty and native shapes were emitted, skip raster quietly. */
  nativeCoversVisuals?: boolean;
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

async function screenshotLayer(
  page: Page,
  layer: Layer,
  scale: number,
): Promise<Buffer> {
  return screenshotClip(
    page,
    {
      x: layer.bounds.x,
      y: layer.bounds.y,
      width: layer.bounds.width,
      height: layer.bounds.height,
    },
    { scale },
  );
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
  return screenshotLayer(page, layer, RASTER_CAPTURE_SCALE);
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
  return screenshotLayer(page, layer, 1);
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
  const hasDomContent = await clipHasVisibleContent(page, layer.bounds);
  if (!hasDomContent && options.iconOnly) {
    await revertTextExclusion(page);
    try {
      const png = await screenshotLayer(page, layer, RASTER_CAPTURE_SCALE);
      if (pngHasVisibleContent(png)) {
        await applyTextExclusion(page, measureResult);
        return png;
      }
    } finally {
      await applyTextExclusion(page, measureResult);
    }
  }

  let png = await captureLayerRaster(page, layer, measureResult, options);
  if (pngHasVisibleContent(png)) {
    return png;
  }

  if (options.iconOnly) {
    await revertTextExclusion(page);
    try {
      png = await screenshotLayer(page, layer, RASTER_CAPTURE_SCALE);
      if (pngHasVisibleContent(png)) {
        await applyTextExclusion(page, measureResult);
        return png;
      }
    } finally {
      await applyTextExclusion(page, measureResult);
    }
  }

  if (options.nativeCoversVisuals) {
    return null;
  }

  throw new Error('Raster clip has no visible pixels after text exclusion');
}
