import { describe, it, expect, beforeAll, afterAll } from 'vitest';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { BrowserSession } from '../../src/browser/context.js';
import { prepareExportEnvironment } from '../../src/browser/export-prep.js';
import { navigateToSlide } from '../../src/browser/slide-nav.js';
import {
  HERO_PILLARS_LABEL,
  INJECTED_CONTENT_CLASS,
  SUPPRESS_BEFORE_CLASS,
  injectKnownContent,
} from '../../src/text/content-inject.js';
import { measureSlideText } from '../../src/text/measure.js';
import { isBrowserAvailable } from '../support/browser-availability.js';

const here = path.dirname(fileURLToPath(import.meta.url));
const fixtureDir = path.resolve(here, '../../fixtures/sample-deck');
const fixtureHtml = path.join(fixtureDir, 'index.html');
const browserAvailable = await isBrowserAvailable();

describe.skipIf(!browserAvailable)('content inject (hero pillars)', () => {
  let session: BrowserSession;
  let deckUrl: string;

  beforeAll(async () => {
    fs.accessSync(fixtureHtml);
    session = new BrowserSession();
    await session.launch();
    deckUrl = session.resolveDeckUrl('index.html', fixtureDir);
  });

  afterAll(async () => {
    await session.close();
  });

  it('injects hero pillar ::before label as a measurable span', async () => {
    const page = session.page;
    await navigateToSlide(page, deckUrl, 1);
    await prepareExportEnvironment(page);

    const injected = await injectKnownContent(page);
    expect(injected).toBe(1);

    const spanInfo = await page.evaluate((cls) => {
      const span = document.querySelector(`.${cls}[data-html2pptx-injected="hero-pillars"]`);
      if (!span) return null;
      const parent = span.parentElement;
      return {
        text: span.textContent,
        isFirstChild: parent?.firstElementChild === span,
        parentClass: parent?.className ?? '',
        beforeContent: parent ? getComputedStyle(parent, '::before').content : '',
      };
    }, INJECTED_CONTENT_CLASS);

    expect(spanInfo).not.toBeNull();
    expect(spanInfo?.text).toBe(HERO_PILLARS_LABEL);
    expect(spanInfo?.parentClass).toContain('hero-pillars');
    expect(spanInfo?.parentClass).toContain(SUPPRESS_BEFORE_CLASS);
    expect(spanInfo?.isFirstChild).toBe(true);
    expect(spanInfo?.beforeContent).toBe('none');

    const result = await measureSlideText(page);
    const injectedRun = result.runs.find(
      (r) => r.tag === 'span' && r.t.toLowerCase() === HERO_PILLARS_LABEL.toLowerCase(),
    );
    expect(injectedRun).toBeDefined();
    expect(injectedRun?.transform).toBe('uppercase');
    expect(injectedRun?.size).toBeCloseTo(11, 0);
  });
});
