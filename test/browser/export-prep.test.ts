import { describe, it, expect, beforeAll, afterAll } from 'vitest';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { PNG } from 'pngjs';
import { BrowserSession } from '../../src/browser/context.js';
import {
  areRevealsFullyVisible,
  isDeckChromeHidden,
  prepareExportEnvironment,
  waitForFontsReady,
} from '../../src/browser/export-prep.js';
import {
  expectedStageScreenshotSize,
  screenshotStage,
} from '../../src/browser/capture.js';
import {
  countSlidesFromHtml,
  navigateToSlide,
  SAMPLE_SLIDE_COUNT,
} from '../../src/browser/slide-nav.js';
import { STAGE_HEIGHT_PX, STAGE_WIDTH_PX } from '../../src/coords.js';
import { isBrowserAvailable } from '../support/browser-availability.js';

const here = path.dirname(fileURLToPath(import.meta.url));
const fixtureDir = path.resolve(here, '../../fixtures/sample-deck');
const fixtureHtml = path.join(fixtureDir, 'index.html');
const browserAvailable = await isBrowserAvailable();

function pngDimensions(buffer: Buffer): { width: number; height: number } {
  const png = PNG.sync.read(buffer);
  return { width: png.width, height: png.height };
}

describe.skipIf(!browserAvailable)('browser export prep (sample deck fixture)', () => {
  let session: BrowserSession;
  let deckUrl: string;

  beforeAll(async () => {
    const html = fs.readFileSync(fixtureHtml, 'utf8');
    const slideCount = countSlidesFromHtml(html);
    expect(slideCount).toBe(SAMPLE_SLIDE_COUNT);

    session = new BrowserSession();
    await session.launch();
    deckUrl = session.resolveDeckUrl('index.html', fixtureDir);
  });

  afterAll(async () => {
    await session.close();
  });

  it('screenshotStage on slide 1 produces 1280×720 PNG', async () => {
    const page = session.page;
    await navigateToSlide(page, deckUrl, 1);
    await prepareExportEnvironment(page);

    const png = await screenshotStage(page);
    const { width, height } = pngDimensions(png);
    const expected = expectedStageScreenshotSize();

    expect(width).toBe(expected.width);
    expect(height).toBe(expected.height);
    expect(width).toBe(STAGE_WIDTH_PX);
    expect(height).toBe(STAGE_HEIGHT_PX);
  });

  it('document.fonts.ready resolves with bundled fonts', async () => {
    const page = session.page;
    await navigateToSlide(page, deckUrl, 1);

    await expect(waitForFontsReady(page)).resolves.toBeUndefined();

    const fontsLoaded = await page.evaluate(async () => {
      await document.fonts.ready;
      return document.fonts.status === 'loaded';
    });
    expect(fontsLoaded).toBe(true);
  });

  it('.reveal elements are fully opaque after export prep', async () => {
    const page = session.page;
    await navigateToSlide(page, deckUrl, 1);
    await prepareExportEnvironment(page);

    expect(await areRevealsFullyVisible(page)).toBe(true);
  });

  it('hides #progress and #counter after export prep', async () => {
    const page = session.page;
    await navigateToSlide(page, deckUrl, 1);
    await prepareExportEnvironment(page);

    expect(await isDeckChromeHidden(page)).toBe(true);

    const progressVisible = await page.locator('#progress').isVisible();
    const counterVisible = await page.locator('#counter').isVisible();
    expect(progressVisible).toBe(false);
    expect(counterVisible).toBe(false);
  });

  it('navigates all 27 slides sequentially', async () => {
    const page = session.page;

    for (let n = 1; n <= SAMPLE_SLIDE_COUNT; n++) {
      await navigateToSlide(page, deckUrl, n);
      await prepareExportEnvironment(page);

      const index = await page.evaluate(() => {
        const slides = document.querySelectorAll('.slide');
        const current = document.querySelector('.slide.current');
        return current ? Array.from(slides).indexOf(current) : -1;
      });
      expect(index).toBe(n - 1);
    }
  });
});
