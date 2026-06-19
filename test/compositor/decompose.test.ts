import { describe, it, expect, beforeAll, afterAll } from 'vitest';
import fs from 'node:fs';
import path from 'node:path';
import os from 'node:os';
import { BrowserSession } from '../../src/browser/context.js';
import { decomposeLayers } from '../../src/compositor/decompose.js';
import { isBrowserAvailable } from '../support/browser-availability.js';

const DECOMPOSE_DECK_HTML = `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<style>
  * { margin: 0; padding: 0; box-sizing: border-box; }
  #stage { width: 1280px; height: 720px; position: relative; background: #fff; }
  .slide { position: absolute; inset: 0; visibility: hidden; }
  .slide.current { visibility: visible; }
  h1 { font: 600 48px/1.1 sans-serif; color: rgb(22, 22, 22); margin: 120px 64px 0; }
  .card {
    position: absolute;
    left: 200px;
    top: 300px;
    width: 320px;
    height: 160px;
    border-radius: 8px;
    background: linear-gradient(180deg, rgb(255, 0, 0) 0%, rgb(0, 0, 255) 100%);
  }
  .solid {
    position: absolute;
    left: 600px;
    top: 300px;
    width: 200px;
    height: 100px;
    border-radius: 12px;
    background: rgb(0, 128, 255);
  }
  .badge {
    position: absolute;
    left: 64px;
    top: 540px;
    padding: 8px 16px;
    border-radius: 8px;
    background: rgb(38, 38, 38);
    color: rgb(244, 244, 244);
    font: 400 14px/1.43 monospace;
  }
</style>
</head>
<body>
<div id="stage">
  <section class="slide current">
    <h1>Title only text</h1>
    <div class="card"></div>
    <div class="solid"></div>
    <span class="badge">Resident Technology Services</span>
  </section>
</div>
</body>
</html>`;
const browserAvailable = await isBrowserAvailable();

describe.skipIf(!browserAvailable)('decomposeLayers', () => {
  let session: BrowserSession;
  let tmpDir: string;

  beforeAll(async () => {
    tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'html2pptx-decompose-'));
    const htmlPath = path.join(tmpDir, 'decompose.html');
    fs.writeFileSync(htmlPath, DECOMPOSE_DECK_HTML);

    session = new BrowserSession();
    await session.launch();
    const deckUrl = session.resolveDeckUrl('decompose.html', tmpDir);
    await session.page.goto(deckUrl, { waitUntil: 'domcontentloaded' });
  });

  afterAll(async () => {
    await session.close();
    fs.rmSync(tmpDir, { recursive: true, force: true });
  });

  it('emits visual layers with bounds and type hints, skipping text-only nodes', async () => {
    const layers = await decomposeLayers(session.page);

    expect(layers.length).toBeGreaterThanOrEqual(2);

    const gradient = layers.find((l) => l.typeHint === 'linear-gradient');
    expect(gradient).toBeDefined();
    expect(gradient!.bounds.width).toBeCloseTo(320, 0);
    expect(gradient!.bounds.height).toBeCloseTo(160, 0);
    expect(gradient!.bounds.x).toBeCloseTo(200, 0);
    expect(gradient!.bounds.y).toBeCloseTo(300, 0);
    expect(gradient!.styles.backgroundImage).toContain('linear-gradient');

    const solid = layers.find((l) => l.typeHint === 'solid-rect');
    expect(solid).toBeDefined();
    expect(solid!.bounds.width).toBeCloseTo(200, 0);
    expect(solid!.styles.backgroundColor).toMatch(/rgb\(0,\s*128,\s*255\)/);

    const textLayer = layers.find((l) => l.tagName === 'h1');
    expect(textLayer).toBeUndefined();
  });

  it('emits the background fill of a leaf-text badge so it paints behind the text', async () => {
    const layers = await decomposeLayers(session.page);

    // A `<span>` whose only content is text but which carries a solid background
    // (a badge/pill/callout) must still surface its fill as a native layer; the
    // text stage draws glyphs on a transparent box and would otherwise drop it.
    const badge = layers.find((l) => l.path.endsWith('.badge'));
    expect(badge).toBeDefined();
    expect(badge!.typeHint).toBe('solid-rect');
    expect(badge!.styles.backgroundColor).toMatch(/rgb\(38,\s*38,\s*38\)/);
    expect(badge!.bounds.x).toBeCloseTo(64, 0);
    expect(badge!.bounds.y).toBeCloseTo(540, 0);
  });

  it('orders layers back to front by z-index and paint order', async () => {
    const layers = await decomposeLayers(session.page);
    for (let i = 1; i < layers.length; i += 1) {
      expect(layers[i].id).toBeGreaterThan(layers[i - 1].id);
    }
  });
});

const PSEUDO_DECK_HTML = `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<style>
  * { margin: 0; padding: 0; box-sizing: border-box; }
  #stage { width: 1280px; height: 720px; position: relative; background: #fff; }
  .slide { position: absolute; inset: 0; visibility: hidden; }
  .slide.current { visibility: visible; }
  .timeline-axis {
    position: absolute;
    left: 100px;
    top: 200px;
    width: 400px;
    height: 4px;
    background: transparent;
  }
  .timeline-axis::before {
    content: '';
    position: absolute;
    inset: 0;
    background: linear-gradient(90deg, rgb(15, 98, 254) 0%, rgb(166, 200, 255) 100%);
  }
  .bullet {
    position: absolute;
    left: 720px;
    top: 260px;
    width: 180px;
    height: 30px;
    background: transparent;
  }
  .bullet::before {
    content: '';
    position: absolute;
    left: 12px;
    top: 9px;
    width: 5px;
    height: 5px;
    border-radius: 50%;
    background: rgb(15, 98, 254);
  }
</style>
</head>
<body>
<div id="stage">
  <section class="slide current">
    <div class="timeline-axis"></div>
    <div class="bullet"></div>
  </section>
</div>
</body>
</html>`;

describe.skipIf(!browserAvailable)('decomposeLayers pseudo elements', () => {
  let session: BrowserSession;
  let tmpDir: string;

  beforeAll(async () => {
    tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'html2pptx-pseudo-'));
    const htmlPath = path.join(tmpDir, 'pseudo.html');
    fs.writeFileSync(htmlPath, PSEUDO_DECK_HTML);

    session = new BrowserSession();
    await session.launch();
    const deckUrl = session.resolveDeckUrl('pseudo.html', tmpDir);
    await session.page.goto(deckUrl, { waitUntil: 'domcontentloaded' });
  });

  afterAll(async () => {
    await session.close();
    fs.rmSync(tmpDir, { recursive: true, force: true });
  });

  it('emits ::before layers when parent has no direct fill', async () => {
    const layers = await decomposeLayers(session.page);
    const pseudo = layers.find((l) => l.path.endsWith('.timeline-axis::before'));
    expect(pseudo).toBeDefined();
    expect(pseudo!.typeHint).toBe('linear-gradient');
    expect(pseudo!.styles.backgroundImage).toContain('linear-gradient');
  });

  it('uses computed pseudo-element bounds instead of the host rectangle', async () => {
    const layers = await decomposeLayers(session.page);
    const pseudo = layers.find((l) => l.path.endsWith('.bullet::before'));
    expect(pseudo).toBeDefined();
    expect(pseudo!.bounds.x).toBeCloseTo(732, 0);
    expect(pseudo!.bounds.y).toBeCloseTo(269, 0);
    expect(pseudo!.bounds.width).toBeCloseTo(5, 0);
    expect(pseudo!.bounds.height).toBeCloseTo(5, 0);
    expect(pseudo!.sourceSelector).toMatch(/data-html2pptx-layer-source/);
    expect(pseudo!.pseudo).toBe('::before');
  });
});
