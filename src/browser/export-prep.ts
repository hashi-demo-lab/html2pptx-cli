import type { Page } from 'playwright';
import { SUPPRESS_BEFORE_CLASS } from '../text/content-inject.js';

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
export async function waitForFontsReady(page: Page): Promise<void> {
  await page.evaluate(async () => {
    await document.fonts.ready;
  });
}

/** Wait for calculator slide render() to populate default outputs (F3) */
export async function waitForCalculatorDefaults(page: Page): Promise<void> {
  const hasCalculator = await page.evaluate(() => !!document.getElementById('in-queue'));
  if (!hasCalculator) return;

  await page.waitForFunction(() => {
    const outQueue = document.getElementById('out-queue');
    const valManual = document.getElementById('val-manual');
    const valAgent = document.getElementById('val-agent');
    if (!outQueue || !valManual || !valAgent) return false;
    return (
      outQueue.textContent === '2 weeks' &&
      valManual.textContent !== '' &&
      valAgent.textContent !== ''
    );
  });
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
