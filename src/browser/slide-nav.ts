import type { Page } from 'playwright';
import { browserNavigationPolicy } from '../resilience/policies.js';

/** Canonical slide count for the vendored sample deck fixture */
export const SAMPLE_SLIDE_COUNT = 27;

/** Build hash fragment for slide activation (KTD11): `#/${n}` */
export function slideHash(slideNumber: number): string {
  return `#/${slideNumber}`;
}

function deckBaseUrl(deckUrl: string): string {
  return deckUrl.replace(/#.*$/, '');
}

async function waitForCurrentSlide(page: Page, slideNumber: number): Promise<void> {
  await page.waitForFunction(
    (n) => {
      const slides = document.querySelectorAll('.slide');
      const current = document.querySelector('.slide.current');
      if (!current || slides.length === 0) return false;
      return Array.from(slides).indexOf(current) === n - 1;
    },
    slideNumber,
    { timeout: 15_000 },
  );
}

/**
 * Navigate to slide `slideNumber` (1-based) via file:// hash routing.
 * Opens the deck on first call; subsequent calls use hashchange.
 */
export async function navigateToSlide(
  page: Page,
  deckUrl: string,
  slideNumber: number,
): Promise<void> {
  if (slideNumber < 1) {
    throw new Error(`slideNumber must be >= 1, got ${slideNumber}`);
  }

  const baseUrl = deckBaseUrl(deckUrl);
  const hash = slideHash(slideNumber);
  const current = page.url();

  if (!current.startsWith(baseUrl)) {
    await browserNavigationPolicy.execute(() =>
      page.goto(`${baseUrl}${hash}`, { waitUntil: 'domcontentloaded', timeout: 15_000 }),
    );
    await browserNavigationPolicy.execute(() => waitForCurrentSlide(page, slideNumber));
  } else if (!current.endsWith(hash)) {
    await browserNavigationPolicy.execute(async () => {
      await Promise.all([
        waitForCurrentSlide(page, slideNumber),
        page.evaluate((h) => {
          location.hash = h;
        }, hash),
      ]);
    });
  }

  await browserNavigationPolicy.execute(() =>
    page.waitForSelector('.slide.current', { state: 'attached' }),
  );
  await browserNavigationPolicy.execute(() => waitForCurrentSlide(page, slideNumber));
}

/** Count `<section class="slide` markers in deck HTML */
export function countSlidesFromHtml(html: string): number {
  return (html.match(/<section class="slide/g) ?? []).length;
}
