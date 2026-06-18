import type { Page } from 'playwright';
import { applyTextExclusion } from '../browser/text-exclusion.js';
import { screenshotClip } from '../browser/capture.js';
import type { MeasureResult } from '../text/measure.js';
import type { Layer } from './layer.js';

export const RASTER_CAPTURE_SCALE = 2;

/**
 * Capture a layer region as PNG with measured text hidden (KTD14) at 2× scale.
 */
export async function captureLayerRaster(
  page: Page,
  layer: Layer,
  measureResult?: MeasureResult,
): Promise<Buffer> {
  await applyTextExclusion(page, measureResult);
  return screenshotClip(
    page,
    {
      x: layer.bounds.x,
      y: layer.bounds.y,
      width: layer.bounds.width,
      height: layer.bounds.height,
    },
    { scale: RASTER_CAPTURE_SCALE },
  );
}

/** Capture a 1× browser crop for per-layer diff comparison. */
export async function captureLayerReference(
  page: Page,
  layer: Layer,
  measureResult?: MeasureResult,
): Promise<Buffer> {
  await applyTextExclusion(page, measureResult);
  return screenshotClip(
    page,
    {
      x: layer.bounds.x,
      y: layer.bounds.y,
      width: layer.bounds.width,
      height: layer.bounds.height,
    },
    { scale: 1 },
  );
}
