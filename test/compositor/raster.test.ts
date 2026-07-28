import { describe, it, expect, beforeAll, afterAll } from 'vitest';
import fs from 'node:fs';
import path from 'node:path';
import os from 'node:os';
import { PNG } from 'pngjs';
import { BrowserSession } from '../../src/browser/context.js';
import { applyTextExclusion, clipHasVisibleContent } from '../../src/browser/text-exclusion.js';
import {
  captureLayerRasterAdaptive,
  hideComponentTextForRaster,
  pngHasVisibleContent,
} from '../../src/compositor/raster.js';
import { measureSlideText } from '../../src/text/measure.js';
import { isBrowserAvailable } from '../support/browser-availability.js';

const TILE_ICON_HTML = `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<style>
  * { margin: 0; padding: 0; box-sizing: border-box; }
  #stage { width: 1280px; height: 720px; position: relative; background: #fff; }
  .slide { position: absolute; inset: 0; padding: 48px 64px; visibility: hidden; }
  .slide.current { visibility: visible; }
  .tile-ic {
    display: block;
    width: 80px;
    height: 80px;
    color: #0f62fe;
    margin-top: 120px;
  }
  .tile-ic svg { width: 100%; height: 100%; display: block; }
  h3 { font: 600 17px/1.3 sans-serif; margin-top: 14px; color: #161616; }
</style>
</head>
<body>
<div id="stage">
  <section class="slide current">
    <span class="tile-ic"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6"><circle cx="12" cy="12" r="8.5" fill="#0f62fe"/></svg></span>
    <h3>Security Risks</h3>
  </section>
</div>
</body>
</html>`;

const TEXT_ONLY_CLIP_HTML = `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<style>
  * { margin: 0; padding: 0; box-sizing: border-box; }
  #stage { width: 1280px; height: 720px; position: relative; background: #fff; }
  .slide { position: absolute; inset: 0; padding: 48px 64px; visibility: hidden; }
  .slide.current { visibility: visible; }
  .label { font: 600 16px/1.4 sans-serif; color: #161616; margin-top: 120px; display: inline-block; width: 120px; height: 24px; }
</style>
</head>
<body>
<div id="stage">
  <section class="slide current">
    <span class="label">Hidden label</span>
  </section>
</div>
</body>
</html>`;

// A radar-style SVG with an explicit viewBox taller than its CSS box, default
// preserveAspectRatio ("xMidYMid meet") and overflow:hidden — the same shape that
// triggers Chromium's geometry shift when axis-label text is hidden for raster.
const RADAR_SVG_HTML = `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<style>
  * { margin: 0; padding: 0; box-sizing: border-box; }
  #stage { width: 1280px; height: 720px; position: relative; background: #fff; }
  .slide { position: absolute; inset: 0; padding: 48px; visibility: hidden; }
  .slide.current { visibility: visible; }
  .radar { width: 340px; height: 274px; display: block; overflow: hidden; }
</style>
</head>
<body>
<div id="stage">
  <section class="slide current">
    <svg viewBox="-36 0 372 300" class="radar">
      <polygon points="150,40 254.6,116 214.7,239 85.3,239 45.4,116" fill="none" stroke="#999"/>
      <text x="150" y="18" text-anchor="middle">Automation</text>
      <text x="227.6" y="256" text-anchor="start">Security</text>
      <text x="72.4" y="256" text-anchor="end">Lifecycle</text>
    </svg>
  </section>
</div>
</body>
</html>`;

describe('pngHasVisibleContent', () => {
  it('detects non-background pixels in PNG buffers', () => {
    const white = new PNG({ width: 2, height: 2 });
    white.data.fill(255);
    expect(pngHasVisibleContent(PNG.sync.write(white))).toBe(false);

    const stroke = new PNG({ width: 4, height: 4 });
    stroke.data.fill(255);
    stroke.data[20] = 15;
    stroke.data[21] = 98;
    stroke.data[22] = 254;
    stroke.data[23] = 255;
    expect(pngHasVisibleContent(PNG.sync.write(stroke))).toBe(true);
  });
});

const browserAvailable = await isBrowserAvailable();

describe.skipIf(!browserAvailable)('captureLayerRasterAdaptive', () => {
  let session: BrowserSession | undefined;
  let tmpDir: string | undefined;

  beforeAll(async () => {
    if (!browserAvailable) return;
    tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'html2pptx-raster-'));
    session = new BrowserSession();
    await session.launch();
  });

  afterAll(async () => {
    await session?.close();
    if (tmpDir) {
      fs.rmSync(tmpDir, { recursive: true, force: true });
    }
  });

  async function loadDeck(html: string, name: string) {
    if (!tmpDir || !session) throw new Error('browser session unavailable');
    const htmlPath = path.join(tmpDir, name);
    fs.writeFileSync(htmlPath, html);
    const deckUrl = session.resolveDeckUrl(name, tmpDir);
    await session.page.goto(deckUrl, { waitUntil: 'domcontentloaded' });
  }

  it('captures tile SVG icons after global text exclusion', async () => {
    await loadDeck(TILE_ICON_HTML, 'tile-ic.html');
    const page = session.page;
    const measureResult = await measureSlideText(page);
    await applyTextExclusion(page, measureResult);

    const bounds = await page.evaluate(() => {
      const stage = document.getElementById('stage')!.getBoundingClientRect();
      const icon = document.querySelector('.tile-ic')!.getBoundingClientRect();
      return {
        x: icon.left - stage.left,
        y: icon.top - stage.top,
        width: icon.width,
        height: icon.height,
      };
    });

    expect(await clipHasVisibleContent(page, bounds, { ignoreTextExclusion: true })).toBe(true);

    const layer = {
      id: 1,
      bounds,
      zIndex: 0,
      typeHint: 'complex' as const,
      styles: {
        backgroundColor: 'transparent',
        backgroundImage: 'none',
        borderTopLeftRadius: '0px',
        borderTopRightRadius: '0px',
        borderBottomLeftRadius: '0px',
        borderBottomRightRadius: '0px',
        boxShadow: 'none',
        opacity: 1,
      },
      tagName: 'span',
      path: '.tile-ic',
    };

    const png = await captureLayerRasterAdaptive(page, layer, measureResult, {
      iconOnly: true,
    });
    expect(png).not.toBeNull();
    expect(pngHasVisibleContent(png!)).toBe(true);
  });

  it('returns null for text-only clips when native covers visuals', async () => {
    await loadDeck(TEXT_ONLY_CLIP_HTML, 'text-only.html');
    const page = session.page;
    const measureResult = await measureSlideText(page);
    await applyTextExclusion(page, measureResult);

    const bounds = await page.evaluate(() => {
      const stage = document.getElementById('stage')!.getBoundingClientRect();
      const label = document.querySelector('.label')!.getBoundingClientRect();
      return {
        x: label.left - stage.left,
        y: label.top - stage.top,
        width: label.width,
        height: label.height,
      };
    });

    expect(await clipHasVisibleContent(page, bounds)).toBe(false);

    const layer = {
      id: 2,
      bounds,
      zIndex: 0,
      typeHint: 'complex' as const,
      styles: {
        backgroundColor: 'transparent',
        backgroundImage: 'none',
        borderTopLeftRadius: '0px',
        borderTopRightRadius: '0px',
        borderBottomLeftRadius: '0px',
        borderBottomRightRadius: '0px',
        boxShadow: 'none',
        opacity: 1,
      },
      tagName: 'span',
      path: '.label',
    };

    const png = await captureLayerRasterAdaptive(page, layer, measureResult, {
      nativeCoversVisuals: true,
    });
    expect(png).toBeNull();
  });

  it('does not reveal measured text for icon-only retries on empty clips', async () => {
    await loadDeck(TEXT_ONLY_CLIP_HTML, 'text-only-icon.html');
    const page = session.page;
    const measureResult = await measureSlideText(page);
    await applyTextExclusion(page, measureResult);

    const bounds = await page.evaluate(() => {
      const stage = document.getElementById('stage')!.getBoundingClientRect();
      const label = document.querySelector('.label')!.getBoundingClientRect();
      return {
        x: label.left - stage.left,
        y: label.top - stage.top,
        width: label.width,
        height: label.height,
      };
    });

    const layer = {
      id: 3,
      bounds,
      zIndex: 0,
      typeHint: 'complex' as const,
      styles: {
        backgroundColor: 'transparent',
        backgroundImage: 'none',
        borderTopLeftRadius: '0px',
        borderTopRightRadius: '0px',
        borderBottomLeftRadius: '0px',
        borderBottomRightRadius: '0px',
        boxShadow: 'none',
        opacity: 1,
      },
      tagName: 'span',
      path: '.label',
    };

    await expect(captureLayerRasterAdaptive(page, layer, measureResult, {
      iconOnly: true,
    })).rejects.toThrow(/no visible pixels/i);

    // Text exclusion suppresses the glyph ink rather than hiding the element, so
    // that a card whose text is its only child keeps painting its own background
    // and border into the raster. The behaviour under test is unchanged: measured
    // text must not become visible again on an icon-only retry.
    const labelInk = await page.evaluate(() => {
      const cs = getComputedStyle(document.querySelector('.label')!);
      return { visibility: cs.visibility, fill: cs.webkitTextFillColor || cs.color };
    });
    expect(
      labelInk.visibility === 'hidden' || /rgba\(.*,\s*0\s*\)/.test(labelInk.fill),
    ).toBe(true);
  });

  it('hides SVG text ink without shifting the rasterized geometry', async () => {
    await loadDeck(RADAR_SVG_HTML, 'radar.html');
    const page = session.page;

    const outerPolyTop = () => page.evaluate(() => {
      const stage = document.getElementById('stage')!.getBoundingClientRect();
      const poly = document.querySelector('.radar polygon')!.getBoundingClientRect();
      return poly.top - stage.top;
    });

    const before = await outerPolyTop();

    // The fix: SVG <text> ink is zeroed, not visibility:hidden, so the geometry
    // does not move. (visibility:hidden would shift the polygon ~10px.)
    await hideComponentTextForRaster(page, ['.radar text']);

    const after = await outerPolyTop();
    expect(after).toBeCloseTo(before, 0);

    const inkState = await page.evaluate(() => {
      const t = document.querySelector('.radar text') as SVGTextElement;
      const cs = getComputedStyle(t);
      return { visibility: cs.visibility, fill: t.style.fill };
    });
    // Ink hidden via fill, glyph still laid out (visibility stays visible).
    expect(inkState.fill).toBe('transparent');
    expect(inkState.visibility).toBe('visible');
  });
});
