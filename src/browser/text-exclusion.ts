import type { Page } from 'playwright';
import { INJECTED_CONTENT_CLASS } from '../text/content-inject.js';
import type { MeasureResult } from '../text/measure.js';

/**
 * Hide measured text and injected content spans before raster capture (KTD14).
 * Uses visibility:hidden to preserve layout; called after measurement, before U5 raster.
 */
export async function applyTextExclusion(page: Page, _result?: MeasureResult): Promise<void> {
  await page.evaluate((injectedClass) => {
    document.querySelectorAll('[data-html2pptx-measured]').forEach((el) => {
      (el as HTMLElement).style.visibility = 'hidden';
    });
    document.querySelectorAll(`.${injectedClass}`).forEach((el) => {
      (el as HTMLElement).style.visibility = 'hidden';
    });
    document.querySelectorAll('text[data-html2pptx-measured]').forEach((el) => {
      (el as SVGTextElement).style.visibility = 'hidden';
    });
  }, INJECTED_CONTENT_CLASS);
}

/** Whether measured / injected text nodes are hidden (layout preserved). */
export async function isTextExcluded(page: Page): Promise<boolean> {
  return page.evaluate((injectedClass) => {
    const nodes = Array.from(document.querySelectorAll('[data-html2pptx-measured]'))
      .concat(Array.from(document.querySelectorAll(`.${injectedClass}`)));
    if (nodes.length === 0) return true;
    return nodes.every((el) => getComputedStyle(el).visibility === 'hidden');
  }, INJECTED_CONTENT_CLASS);
}
