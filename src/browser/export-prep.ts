import type { Page } from 'playwright';
import { getLogger } from '../logging/logger.js';
import { SUPPRESS_BEFORE_CLASS } from '../text/content-inject.js';

/** Max wait for bundled @font-face fonts to finish loading. */
export const FONTS_READY_TIMEOUT_MS = 30_000;

/** Max wait for calculator slide default outputs (sample deck slide 21). */
export const CALCULATOR_DEFAULTS_TIMEOUT_MS = 30_000;

/** CSS injected before capture to freeze deck state for export */
export const EXPORT_PREP_CSS = `
*, *::before, *::after {
  animation: none !important;
  transition: none !important;
}
.slide, .slide.current, .slide.leaving {
  transition: none !important;
}
.reveal, .reveal.d1, .reveal.d2, .reveal.d3 {
  opacity: 1 !important;
  transform: none !important;
  animation: none !important;
}
#progress, #counter, #help {
  display: none !important;
  visibility: hidden !important;
}
.${SUPPRESS_BEFORE_CLASS}::before {
  content: none !important;
  visibility: hidden !important;
}
`.trim();

const EXPORT_STYLE_ID = 'html2pptx-export-prep';

/** Inject export-prep stylesheet once per page */
export async function injectExportPrepCss(page: Page): Promise<void> {
  await page.evaluate(
    ({ css, id }) => {
      if (document.getElementById(id)) return;
      const style = document.createElement('style');
      style.id = id;
      style.textContent = css;
      document.head.appendChild(style);
    },
    { css: EXPORT_PREP_CSS, id: EXPORT_STYLE_ID },
  );
}

/** Wait for bundled @font-face fonts to finish loading */
export async function waitForFontsReady(
  page: Page,
  timeoutMs: number = FONTS_READY_TIMEOUT_MS,
): Promise<void> {
  await Promise.race([
    page.evaluate(() => document.fonts.ready),
    new Promise<void>((_resolve, reject) =>
      setTimeout(() => reject(new Error(`waitForFontsReady timed out after ${timeoutMs}ms`)), timeoutMs),
    ),
  ]);
}

/** Wait for calculator slide render() to populate default outputs (F3) */
export async function waitForCalculatorDefaults(
  page: Page,
  timeoutMs: number = CALCULATOR_DEFAULTS_TIMEOUT_MS,
): Promise<void> {
  const hasCalculator = await page.evaluate(() => !!document.getElementById('in-queue'));
  if (!hasCalculator) return;

  const log = getLogger().child({ component: 'export-prep' });
  const started = Date.now();
  try {
    await page.waitForFunction(
      () => {
        const outQueue = document.getElementById('out-queue');
        const valManual = document.getElementById('val-manual');
        const valAgent = document.getElementById('val-agent');
        if (!outQueue || !valManual || !valAgent) return false;
        return (
          outQueue.textContent !== '' &&
          valManual.textContent !== '' &&
          valAgent.textContent !== ''
        );
      },
      undefined,
      { timeout: timeoutMs },
    );
    log.debug({ durationMs: Date.now() - started }, 'calculator defaults ready');
  } catch (err) {
    log.warn(
      { durationMs: Date.now() - started, timeoutMs, err: (err as Error).message },
      'calculator defaults wait timed out; continuing',
    );
  }
}

/** Full export environment prep: CSS, fonts, interactive defaults */
export async function prepareExportEnvironment(page: Page): Promise<void> {
  await injectExportPrepCss(page);
  await waitForFontsReady(page);
  await waitForCalculatorDefaults(page);
}

/** Check whether deck chrome elements are hidden after export prep */
export async function isDeckChromeHidden(page: Page): Promise<boolean> {
  return page.evaluate(() => {
    for (const id of ['progress', 'counter', 'help'] as const) {
      const el = document.getElementById(id);
      if (!el) continue;
      const style = getComputedStyle(el);
      if (style.display !== 'none' && style.visibility !== 'hidden') return false;
    }
    return true;
  });
}

/** Check all `.reveal` elements on the current slide are fully opaque */
export async function areRevealsFullyVisible(page: Page): Promise<boolean> {
  return page.evaluate(() => {
    const reveals = document.querySelectorAll('.slide.current .reveal');
    if (reveals.length === 0) return true;
    return Array.from(reveals).every((el) => {
      const opacity = parseFloat(getComputedStyle(el).opacity);
      return opacity >= 0.99;
    });
  });
}
