import { describe, it, expect, beforeAll, afterAll } from 'vitest';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { BrowserSession } from '../../src/browser/context.js';
import { prepareExportEnvironment } from '../../src/browser/export-prep.js';
import {
  countSlidesFromHtml,
  navigateToSlide,
  PICKLES_SLIDE_COUNT,
} from '../../src/browser/slide-nav.js';
import { EXIT_CODES } from '../../src/cli/exit-codes.js';
import { mapComponent, matchComponent, type ComponentSpec } from '../../src/compositor/component-registry.js';
import { isBrowserAvailable } from '../support/browser-availability.js';

const here = path.dirname(fileURLToPath(import.meta.url));
const fixtureDir = path.resolve(here, '../../fixtures/pickles');
const fixtureHtml = path.join(fixtureDir, 'index.html');
const browserAvailable = await isBrowserAvailable();

/** Discover catalog components on the active slide via Playwright. */
async function discoverComponents(session: BrowserSession): Promise<ComponentSpec[]> {
  return session.page.evaluate(() => {
    const slide = document.querySelector('.slide.current');
    if (!slide) return [];

    const selectors = [
      'table.data-table',
      'svg.radar',
      '.tile-ic',
      '.timeline',
      '.tag',
      '.phase-tag',
      '.calc-tag',
      '.quad',
      '.guard-grid',
      '.score-row',
      '.gap-map',
      '.process-flow',
      '.roadmap-grid',
      '.stat-cols',
      '.benefit-cols',
      '.next-cols',
      '.calc',
    ];

    const stage = document.getElementById('stage')!.getBoundingClientRect();
    const specs: Array<{
      id: string;
      rootSelector: string;
      bounds: { x: number; y: number; w: number; h: number };
      classes: string[];
      tagName: string;
      dataName?: string;
    }> = [];

    for (const sel of selectors) {
      const nodes = slide.querySelectorAll(sel);
      nodes.forEach((el, idx) => {
        const rect = el.getBoundingClientRect();
        if (rect.width < 2 || rect.height < 2) return;
        const slideEl = slide as HTMLElement;
        const dataName = slideEl.dataset.name;
        specs.push({
          id: `${sel}-${idx}`,
          rootSelector: sel,
          bounds: {
            x: rect.left - stage.left,
            y: rect.top - stage.top,
            w: rect.width,
            h: rect.height,
          },
          classes: [...el.classList],
          tagName: el.tagName,
          dataName,
        });
      });
    }
    return specs;
  });
}

describe.skipIf(!browserAvailable)('Pickles deck component integration', () => {
  let session: BrowserSession;
  let deckUrl: string;

  beforeAll(async () => {
    const html = fs.readFileSync(fixtureHtml, 'utf8');
    expect(countSlidesFromHtml(html)).toBe(PICKLES_SLIDE_COUNT);

    session = new BrowserSession();
    await session.launch();
    deckUrl = session.resolveDeckUrl('index.html', fixtureDir);
    await session.page.goto(deckUrl, { waitUntil: 'domcontentloaded' });
    await prepareExportEnvironment(session.page);
  });

  afterAll(async () => {
    await session.close();
  });

  it('maps discovered components on every slide without throw', async () => {
    const slideResults: Array<{ slide: number; components: number; mapped: number }> = [];

    for (let slide = 1; slide <= PICKLES_SLIDE_COUNT; slide += 1) {
      await navigateToSlide(session.page, deckUrl, slide);
      const specs = await discoverComponents(session);

      let mapped = 0;
      for (const spec of specs) {
        const entry = matchComponent(spec);
        if (!entry) continue;
        const result = mapComponent(spec, 10);
        expect(result.nextShapeId).toBeGreaterThanOrEqual(10);
        mapped += 1;
      }

      slideResults.push({ slide, components: specs.length, mapped });
    }

    expect(slideResults).toHaveLength(PICKLES_SLIDE_COUNT);
    const totalMapped = slideResults.reduce((n, s) => n + s.mapped, 0);
    expect(totalMapped).toBeGreaterThan(0);
  });

  it(
    'converts full 27-slide deck via pipeline',
    { timeout: 1_800_000 },
    async () => {
      const { runConvertPipeline } = await import('../../src/convert/pipeline.js');
      const outPath = path.join(fixtureDir, '..', '..', 'tmp-pickles-integration.pptx');
      const code = await runConvertPipeline(fixtureHtml, {
        output: outPath,
        perLayerDiffTimeoutMs: 5_000,
        allowNetwork: true,
      });
      expect(code).toBe(EXIT_CODES.SUCCESS);
      expect(fs.existsSync(outPath)).toBe(true);
      fs.rmSync(outPath, { force: true });
    },
  );
});
