import type { Page } from 'playwright';
import { cropPng, scalePngNearest, pngWidth } from '../png/process.js';
import { STAGE_HEIGHT_PX, STAGE_WIDTH_PX } from '../coords.js';

export interface ClipBounds {
  x: number;
  y: number;
  width: number;
  height: number;
}

export interface ScreenshotClipOptions {
  /** CSS scale applied to #stage before clipping (sample deck SETUP pattern) */
  scale?: number;
}

/**
 * Caches one full #stage screenshot per slide DOM state.
 * Call invalidate() after any capture-affecting DOM mutation.
 */
export class StageCapture {
  private cached: Buffer | null = null;

  invalidate(): void {
    this.cached = null;
  }

  async getFullStage(page: Page): Promise<Buffer> {
    if (!this.cached) {
      this.cached = await screenshotStage(page);
    }
    return this.cached;
  }
}

/** Hide elements by selector without affecting layout (text-exclusion precursor) */
export async function hideElements(page: Page, selectors: string[]): Promise<void> {
  await page.evaluate((sels) => {
    for (const sel of sels) {
      document.querySelectorAll(sel).forEach((el) => {
        (el as HTMLElement).style.visibility = 'hidden';
      });
    }
  }, selectors);
}

/** Apply stage scale transform for crisp high-DPI capture */
export async function applyStageScale(page: Page, scale: number): Promise<void> {
  await page.evaluate((s) => {
    const stage = document.getElementById('stage');
    if (!stage) throw new Error('#stage not found');
    stage.style.transform = `scale(${s})`;
    stage.style.transformOrigin = 'top left';
  }, scale);
}

/** Reset #stage to viewport-fit scale(1) */
export async function resetStageScale(page: Page): Promise<void> {
  await page.evaluate(() => {
    const stage = document.getElementById('stage');
    if (!stage) return;
    stage.style.transform = 'scale(1)';
    stage.style.transformOrigin = 'center center';
  });
}

/** Screenshot the 1280×720 #stage element */
export async function screenshotStage(page: Page): Promise<Buffer> {
  const stage = page.locator('#stage');
  await stage.waitFor({ state: 'visible' });
  return stage.screenshot({ type: 'png' });
}

function normalizeClipBounds(bounds: ClipBounds): { x: number; y: number; width: number; height: number } {
  const x = Math.max(0, Math.min(Math.round(bounds.x), STAGE_WIDTH_PX - 1));
  const y = Math.max(0, Math.min(Math.round(bounds.y), STAGE_HEIGHT_PX - 1));
  const width = Math.min(Math.round(bounds.width), STAGE_WIDTH_PX - x);
  const height = Math.min(Math.round(bounds.height), STAGE_HEIGHT_PX - y);
  if (width < 1 || height < 1) {
    throw new Error(
      `Invalid clip bounds ${JSON.stringify(bounds)} for ${STAGE_WIDTH_PX}×${STAGE_HEIGHT_PX} stage`,
    );
  }
  return { x, y, width, height };
}

/**
 * Crop a full-stage PNG without re-screenshotting.
 *
 * The stage screenshot is captured at the context's deviceScaleFactor, so its
 * pixel width can exceed the 1280 CSS-px stage. Clip bounds arrive in CSS px, so
 * scale them by the ratio actually present in the buffer before cropping - the
 * crop is then real device pixels, not an upscale.
 *
 * `options.scale` remains supported for callers that want MORE resolution than the
 * capture already provides, but it is only applied to make up the shortfall:
 * previously a 1x capture was blown up with nearest-neighbour, which produced a
 * larger file with no extra detail and visibly blocky logos and diagrams.
 */
export async function clipStagePng(
  fullStage: Buffer,
  bounds: ClipBounds,
  options: ScreenshotClipOptions = {},
): Promise<Buffer> {
  const { x, y, width, height } = normalizeClipBounds(bounds);
  const requested = options.scale ?? 1;
  const dpr = (await pngWidth(fullStage)) / STAGE_WIDTH_PX;
  const cropped = await cropPng(
    fullStage,
    Math.round(x * dpr),
    Math.round(y * dpr),
    Math.max(1, Math.round(width * dpr)),
    Math.max(1, Math.round(height * dpr)),
  );
  const shortfall = requested / dpr;
  return shortfall > 1 ? scalePngNearest(cropped, Math.round(shortfall)) : cropped;
}

/**
 * Capture a clip region relative to #stage.
 * When stageCapture is provided, reuses one full-stage screenshot per slide.
 */
export async function screenshotClip(
  page: Page,
  bounds: ClipBounds,
  options: ScreenshotClipOptions = {},
  stageCapture?: StageCapture,
): Promise<Buffer> {
  const full = stageCapture ? await stageCapture.getFullStage(page) : await screenshotStage(page);
  return clipStagePng(full, bounds, options);
}

/** Expected PNG dimensions for a 1× stage screenshot */
export function expectedStageScreenshotSize(): { width: number; height: number } {
  return { width: STAGE_WIDTH_PX, height: STAGE_HEIGHT_PX };
}
