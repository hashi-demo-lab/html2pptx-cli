import { describe, it, expect, beforeAll, afterAll } from 'vitest';
import fs from 'node:fs';
import path from 'node:path';
import os from 'node:os';
import { BrowserSession } from '../../src/browser/context.js';
import { applyTextExclusion, isTextExcluded } from '../../src/browser/text-exclusion.js';
import { measureSlideText } from '../../src/text/measure.js';
import { isBrowserAvailable } from '../support/browser-availability.js';

const EXCLUSION_DECK_HTML = `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<style>
  * { margin: 0; padding: 0; box-sizing: border-box; }
  #stage { width: 1280px; height: 720px; position: relative; background: #fff; }
  .slide { position: absolute; inset: 0; padding: 48px 64px; visibility: hidden; }
  .slide.current { visibility: visible; }
  h1 { font: 600 48px/1.1 sans-serif; color: rgb(22, 22, 22); margin-top: 120px; }
  p { font: 400 18px/1.4 sans-serif; margin-top: 16px; }
</style>
</head>
<body>
<div id="stage">
  <section class="slide current">
    <h1>Title Text</h1>
    <p>Body copy for exclusion test</p>
  </section>
</div>
</body>
</html>`;
const browserAvailable = await isBrowserAvailable();

describe.skipIf(!browserAvailable)('text exclusion before raster', () => {
  let session: BrowserSession;
  let tmpDir: string;

  beforeAll(async () => {
    tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'html2pptx-exclusion-'));
    const htmlPath = path.join(tmpDir, 'exclusion.html');
    fs.writeFileSync(htmlPath, EXCLUSION_DECK_HTML);

    session = new BrowserSession();
    await session.launch();
    const deckUrl = session.resolveDeckUrl('exclusion.html', tmpDir);
    await session.page.goto(deckUrl, { waitUntil: 'domcontentloaded' });
  });

  afterAll(async () => {
    await session.close();
    fs.rmSync(tmpDir, { recursive: true, force: true });
  });

  it('hides measured text with visibility:hidden while preserving layout', async () => {
    const page = session.page;

    const beforeLayout = await page.evaluate(() => {
      const h1 = document.querySelector('h1')!;
      const r = h1.getBoundingClientRect();
      return { w: r.width, h: r.height };
    });

    const result = await measureSlideText(page);
    expect(result.runs.length).toBeGreaterThanOrEqual(2);

    await applyTextExclusion(page, result);
    expect(await isTextExcluded(page)).toBe(true);

    const after = await page.evaluate(() => {
      const h1 = document.querySelector('h1') as HTMLElement;
      const p = document.querySelector('p') as HTMLElement;
      const h1Rect = h1.getBoundingClientRect();
      return {
        h1Visibility: getComputedStyle(h1).visibility,
        pVisibility: getComputedStyle(p).visibility,
        h1W: h1Rect.width,
        h1H: h1Rect.height,
        h1Display: getComputedStyle(h1).display,
      };
    });

    expect(after.h1Visibility).toBe('hidden');
    expect(after.pVisibility).toBe('hidden');
    expect(after.h1Display).not.toBe('none');
    expect(after.h1W).toBeCloseTo(beforeLayout.w, 1);
    expect(after.h1H).toBeCloseTo(beforeLayout.h, 1);
  });
});
