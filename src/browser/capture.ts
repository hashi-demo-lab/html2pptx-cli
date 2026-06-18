import type { Page } from 'playwright';
import { PNG } from 'pngjs';
import { STAGE_HEIGHT_PX, STAGE_WIDTH_PX } from '../coords.js';

export interface ClipBounds {
  x: number;
  y: number;
  width: number;
  height: number;
}

export interface ScreenshotClipOptions {
  /** CSS scale applied to #stage before clipping (Pickles SETUP pattern) */
  scale?: number;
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

function cropPngBuffer(src: Buffer, x: number, y: number, width: number, height: number): Buffer {
  const png = PNG.sync.read(src);
  const cropped = new PNG({ width, height });
  for (let row = 0; row < height; row += 1) {
    const srcStart = ((y + row) * png.width + x) * 4;
    const dstStart = row * width * 4;
    png.data.copy(cropped.data, dstStart, srcStart, srcStart + width * 4);
  }
  return PNG.sync.write(cropped);
}

/**
 * Capture a clip region relative to #stage.
 * Uses a full-stage screenshot plus crop for reliable bounds handling.
 */
export async function screenshotClip(
  page: Page,
  bounds: ClipBounds,
  options: ScreenshotClipOptions = {},
): Promise<Buffer> {
  const scale = options.scale ?? 1;
  const previousScale = scale === 1
    ? null
    : await page.evaluate(() => {
        const stage = document.getElementById('stage');
        if (!stage) return null;
        return {
          transform: stage.style.transform,
          transformOrigin: stage.style.transformOrigin,
        };
      });

  try {
    if (scale !== 1) {
      await applyStageScale(page, scale);
    }

    const x = Math.max(0, Math.min(Math.round(bounds.x), STAGE_WIDTH_PX - 1));
    const y = Math.max(0, Math.min(Math.round(bounds.y), STAGE_HEIGHT_PX - 1));
    const width = Math.min(Math.round(bounds.width), STAGE_WIDTH_PX - x);
    const height = Math.min(Math.round(bounds.height), STAGE_HEIGHT_PX - y);
    if (width < 1 || height < 1) {
      throw new Error(
        `Invalid clip bounds ${JSON.stringify(bounds)} for ${STAGE_WIDTH_PX}×${STAGE_HEIGHT_PX} stage`,
      );
    }

    const full = await screenshotStage(page);
    const cropped = cropPngBuffer(full, x, y, width, height);

    if (scale === 1) {
      return cropped;
    }

    const src = PNG.sync.read(cropped);
    const scaled = new PNG({ width: width * scale, height: height * scale });
    for (let dy = 0; dy < scaled.height; dy += 1) {
      for (let dx = 0; dx < scaled.width; dx += 1) {
        const sx = Math.min(src.width - 1, Math.floor(dx / scale));
        const sy = Math.min(src.height - 1, Math.floor(dy / scale));
        const srcIdx = (sy * src.width + sx) * 4;
        const dstIdx = (dy * scaled.width + dx) * 4;
        scaled.data[dstIdx] = src.data[srcIdx];
        scaled.data[dstIdx + 1] = src.data[srcIdx + 1];
        scaled.data[dstIdx + 2] = src.data[srcIdx + 2];
        scaled.data[dstIdx + 3] = src.data[srcIdx + 3];
      }
    }
    return PNG.sync.write(scaled);
  } finally {
    if (previousScale) {
      await page.evaluate((prev) => {
        const stage = document.getElementById('stage');
        if (!stage || !prev) return;
        stage.style.transform = prev.transform;
        stage.style.transformOrigin = prev.transformOrigin;
      }, previousScale);
    }
  }
}

/** Expected PNG dimensions for a 1× stage screenshot */
export function expectedStageScreenshotSize(): { width: number; height: number } {
  return { width: STAGE_WIDTH_PX, height: STAGE_HEIGHT_PX };
}
