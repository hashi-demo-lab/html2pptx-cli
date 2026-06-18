import type { Page } from 'playwright';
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

/**
 * Capture a clip region relative to #stage.
 * When scale > 1, applies CSS scale to #stage (adapted from Pickles SETUP).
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

    const stageBox = await page.locator('#stage').boundingBox();
    if (!stageBox) {
      throw new Error('#stage bounding box unavailable');
    }

    const clip = {
      x: stageBox.x + bounds.x * scale,
      y: stageBox.y + bounds.y * scale,
      width: bounds.width * scale,
      height: bounds.height * scale,
    };

    return page.screenshot({ type: 'png', clip });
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
