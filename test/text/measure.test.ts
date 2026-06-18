import { describe, it, expect, beforeAll, afterAll } from 'vitest';
import fs from 'node:fs';
import path from 'node:path';
import os from 'node:os';
import { BrowserSession } from '../../src/browser/context.js';
import { measureSlideText } from '../../src/text/measure.js';
import { STAGE_HEIGHT_PX, STAGE_WIDTH_PX } from '../../src/coords.js';
import { isBrowserAvailable } from '../support/browser-availability.js';

const MINIMAL_DECK_HTML = `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<style>
  * { margin: 0; padding: 0; box-sizing: border-box; }
  #stage { width: 1280px; height: 720px; position: relative; background: #fff; }
  .slide { position: absolute; inset: 0; padding: 48px 64px; visibility: hidden; }
  .slide.current { visibility: visible; }
  h1 { font: 600 48px/1.1 sans-serif; color: rgb(22, 22, 22); margin-top: 120px; }
  p.wrap { font: 400 16px/1.4 sans-serif; color: rgb(22, 22, 22); width: 180px; }
</style>
</head>
<body>
<div id="stage">
  <section class="slide current"><h1>Hello World</h1></section>
</div>
</body>
</html>`;

const MULTILINE_DECK_HTML = `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<style>
  * { margin: 0; padding: 0; box-sizing: border-box; }
  #stage { width: 1280px; height: 720px; position: relative; background: #fff; }
  .slide { position: absolute; inset: 0; padding: 48px 64px; visibility: hidden; }
  .slide.current { visibility: visible; }
  h1 { font: 600 48px/1.1 sans-serif; color: rgb(22, 22, 22); margin-top: 120px; }
  p.wrap { font: 400 16px/1.4 sans-serif; color: rgb(22, 22, 22); width: 180px; }
</style>
</head>
<body>
<div id="stage">
  <section class="slide current">
    <h1>AI Readiness<br>Assessment</h1>
    <p class="wrap">one two three four five six seven eight</p>
  </section>
</div>
</body>
</html>`;

const TABLE_TAG_DECK_HTML = `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<style>
  * { margin: 0; padding: 0; box-sizing: border-box; }
  #stage { width: 1280px; height: 720px; position: relative; background: #fff; }
  .slide { position: absolute; inset: 0; padding: 48px 64px; visibility: hidden; }
  .slide.current { visibility: visible; }
  table { border-collapse: collapse; margin-top: 80px; }
  td { font: 400 12px/1.4 sans-serif; padding: 8px 10px; color: rgb(22, 22, 22); }
  .tag { display: inline-block; font: 400 12px/1.33 sans-serif; padding: 4px 8px; background: #edf5ff; color: #0f62fe; }
</style>
</head>
<body>
<div id="stage">
  <section class="slide current"><table class="data-table"><tbody><tr><td><span class="tag tag-quality">Quality</span></td></tr></tbody></table></section>
</div>
</body>
</html>`;
const browserAvailable = await isBrowserAvailable();

describe.skipIf(!browserAvailable)('text measure', () => {
  let session: BrowserSession;
  let deckUrl: string;
  let tmpDir: string;

  beforeAll(async () => {
    tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'html2pptx-measure-'));
    const htmlPath = path.join(tmpDir, 'single-h1.html');
    fs.writeFileSync(htmlPath, MINIMAL_DECK_HTML);

    session = new BrowserSession();
    await session.launch();
    deckUrl = session.resolveDeckUrl('single-h1.html', tmpDir);
    await session.page.goto(deckUrl, { waitUntil: 'domcontentloaded' });
  });

  afterAll(async () => {
    await session.close();
    fs.rmSync(tmpDir, { recursive: true, force: true });
  });

  it('extracts a single h1 with position, size, and color', async () => {
    const page = session.page;
    const result = await measureSlideText(page);

    expect(result.sw).toBeCloseTo(STAGE_WIDTH_PX, 0);
    expect(result.sh).toBeCloseTo(STAGE_HEIGHT_PX, 0);

    const h1Runs = result.runs.filter((r) => r.tag === 'h1');
    expect(h1Runs).toHaveLength(1);

    const run = h1Runs[0];
    expect(run.t).toBe('Hello World');
    expect(run.size).toBeCloseTo(48, 0);
    expect(run.w).toBeGreaterThan(100);
    expect(run.h).toBeGreaterThan(40);
    expect(run.x).toBeGreaterThanOrEqual(64);
    expect(run.y).toBeGreaterThan(100);
    expect(run.color).toMatch(/rgb\(22,\s*22,\s*22\)/);
    expect(run.weight).toMatch(/600|bold/i);
    expect(run.idx).toBe(0);

    const marked = await page.evaluate(() =>
      document.querySelector('h1')?.getAttribute('data-html2pptx-measured'),
    );
    expect(marked).toBe('0');
  });

  it('splits <br> and wrapped text into one run per visual line', async () => {
    const htmlPath = path.join(tmpDir, 'multiline.html');
    fs.writeFileSync(htmlPath, MULTILINE_DECK_HTML);
    await session.page.goto(session.resolveDeckUrl('multiline.html', tmpDir), { waitUntil: 'domcontentloaded' });

    const result = await measureSlideText(session.page);

    // <h1>AI Readiness<br>Assessment</h1> → two runs, one per line, stacked.
    const h1Runs = result.runs.filter((r) => r.tag === 'h1');
    expect(h1Runs.map((r) => r.t)).toEqual(['AI Readiness', 'Assessment']);
    expect(h1Runs[1].y).toBeGreaterThan(h1Runs[0].y);
    // Each line keeps the h1's font size/weight/color.
    expect(h1Runs[0].size).toBeCloseTo(48, 0);
    expect(h1Runs[1].size).toBeCloseTo(48, 0);
    expect(h1Runs[1].weight).toMatch(/600|bold/i);

    // A soft-wrapped paragraph also yields multiple stacked line runs whose
    // concatenated text reconstructs the original content.
    const pRuns = result.runs.filter((r) => r.tag === 'p');
    expect(pRuns.length).toBeGreaterThan(1);
    expect(pRuns.map((r) => r.t).join(' ')).toBe('one two three four five six seven eight');
    for (let i = 1; i < pRuns.length; i += 1) {
      expect(pRuns[i].y).toBeGreaterThan(pRuns[i - 1].y);
    }
  });

  it('measures table cell text without duplicating nested tag runs', async () => {
    const htmlPath = path.join(tmpDir, 'table-tag.html');
    fs.writeFileSync(htmlPath, TABLE_TAG_DECK_HTML);
    await session.page.goto(session.resolveDeckUrl('table-tag.html', tmpDir), { waitUntil: 'domcontentloaded' });

    const result = await measureSlideText(session.page);
    expect(result.runs.filter((r) => r.tag === 'td').map((r) => r.t)).toEqual(['Quality']);
    expect(result.runs.some((r) => r.tag === 'span' && r.t === 'Quality')).toBe(false);
  });
});
