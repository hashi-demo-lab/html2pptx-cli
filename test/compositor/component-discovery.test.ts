import { describe, it, expect, beforeAll, afterAll } from 'vitest';
import fs from 'node:fs';
import path from 'node:path';
import os from 'node:os';
import { BrowserSession } from '../../src/browser/context.js';
import {
  discoverComponents,
  discoverLegendSwatches,
  orderComponentsForPaint,
  selectorsForSpecs,
} from '../../src/compositor/component-discovery.js';
import type { ComponentSpec } from '../../src/compositor/component-registry.js';
import { isBrowserAvailable } from '../support/browser-availability.js';

describe('selectorsForSpecs', () => {
  it('includes selectors only for registry-matched components', () => {
    const specs: ComponentSpec[] = [
      {
        id: 'tag-0',
        rootSelector: '.tag',
        bounds: { x: 0, y: 0, w: 40, h: 20 },
        classes: ['tag', 'tag-info'],
        tagName: 'SPAN',
      },
      {
        id: 'unknown-0',
        rootSelector: '.not-in-catalog',
        bounds: { x: 0, y: 0, w: 10, h: 10 },
        classes: ['not-in-catalog'],
        tagName: 'DIV',
      },
    ];

    expect(selectorsForSpecs(specs)).toEqual(['.tag']);
  });
});

describe('orderComponentsForPaint', () => {
  const spec = (id: string, bounds: ComponentSpec['bounds']): ComponentSpec => ({
    id,
    rootSelector: `#${id}`,
    bounds,
    classes: [id],
    tagName: 'DIV',
  });

  it('moves an enclosing container before the components nested inside it', () => {
    // Discovery order puts the icons first and the container quad last (the
    // icon-on-card occlusion bug). The quad must end up first so its card fill
    // paints beneath the icons rather than over them.
    const icon0 = spec('tile-ic-0', { x: 50, y: 50, w: 26, h: 26 });
    const icon1 = spec('tile-ic-1', { x: 400, y: 50, w: 26, h: 26 });
    const quad = spec('quad', { x: 40, y: 40, w: 600, h: 300 });

    const ordered = orderComponentsForPaint([icon0, icon1, quad]);

    expect(ordered.map((s) => s.id)).toEqual(['quad', 'tile-ic-0', 'tile-ic-1']);
    expect(ordered.indexOf(quad)).toBeLessThan(ordered.indexOf(icon0));
    expect(ordered.indexOf(quad)).toBeLessThan(ordered.indexOf(icon1));
  });

  it('keeps discovery order for equal-area / non-nested components (stable)', () => {
    const a = spec('a', { x: 0, y: 0, w: 100, h: 100 });
    const b = spec('b', { x: 200, y: 0, w: 100, h: 100 });
    const c = spec('c', { x: 400, y: 0, w: 100, h: 100 });

    const ordered = orderComponentsForPaint([a, b, c]);

    expect(ordered.map((s) => s.id)).toEqual(['a', 'b', 'c']);
  });

  it('preserves an already-correct container-first order', () => {
    // A data table (large, discovered first) with tag pills nested inside it is
    // already in the right order; the area sort must not disturb it.
    const table = spec('table', { x: 0, y: 0, w: 800, h: 400 });
    const tag0 = spec('tag-0', { x: 100, y: 100, w: 40, h: 20 });
    const tag1 = spec('tag-1', { x: 100, y: 200, w: 40, h: 20 });

    const ordered = orderComponentsForPaint([table, tag0, tag1]);

    expect(ordered.map((s) => s.id)).toEqual(['table', 'tag-0', 'tag-1']);
  });
});

const COMPONENT_META_HTML = `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<style>
  * { box-sizing: border-box; }
  #stage { width: 1280px; height: 720px; position: relative; background: #fff; }
  .slide { position: absolute; inset: 0; visibility: hidden; padding: 40px; }
  .slide.current { visibility: visible; }
  .quad { display: grid; grid-template-columns: 1fr 1fr; gap: 10px; width: 300px; }
  .tile { height: 80px; background: #f4f4f4; }
  .timeline { position: absolute; left: 100px; top: 180px; width: 420px; height: 120px; }
  .timeline-axis { position: relative; width: 400px; height: 4px; margin-left: 10px; }
  .timeline-axis::before { content: ""; position: absolute; left: 20px; top: 0; width: 360px; height: 4px; background: #0f62fe; }
  .tl-node { position: absolute; top: -12px; width: 24px; height: 24px; border-radius: 50%; background: #0f62fe; }
  .tl-node.one { left: 20px; }
  .tl-node.two { left: 200px; }
  .calc { position: absolute; left: 100px; top: 340px; width: 400px; }
  .cbar-track { width: 300px; height: 12px; display: flex; }
  .cbar-fill.queue { width: 40%; background: #ffd9be; }
  .cbar-fill.build { width: 60%; background: #ff832b; }
</style>
</head>
<body>
<div id="stage">
  <section class="slide current" data-name="Meta">
    <div class="quad"><div class="tile"></div><div class="tile"></div></div>
    <div class="timeline">
      <div class="timeline-axis"><span class="tl-node one">1</span><span class="tl-node two">2</span></div>
    </div>
    <div class="calc">
      <div class="cbar"><span class="cbar-label">Today</span><div class="cbar-track"><div class="cbar-fill queue"></div><div class="cbar-fill build"></div></div></div>
    </div>
  </section>
</div>
</body>
</html>`;

const browserAvailable = await isBrowserAvailable();

describe.skipIf(!browserAvailable)('discoverComponents metadata', () => {
  let session: BrowserSession;
  let tmpDir: string;

  beforeAll(async () => {
    tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'html2pptx-component-meta-'));
    fs.writeFileSync(path.join(tmpDir, 'meta.html'), COMPONENT_META_HTML);
    session = new BrowserSession();
    await session.launch();
    await session.page.goto(session.resolveDeckUrl('meta.html', tmpDir), { waitUntil: 'domcontentloaded' });
  });

  afterAll(async () => {
    await session.close();
    fs.rmSync(tmpDir, { recursive: true, force: true });
  });

  it('populates instance selectors and layout/timeline/calculator meta', async () => {
    const specs = await discoverComponents(session.page);

    const quad = specs.find((s) => s.classes.includes('quad'));
    expect(quad?.rootSelector).toMatch(/data-html2pptx-component-id/);
    expect(quad?.sourceSelector).toBe(quad?.rootSelector);
    expect((quad?.meta?.cards as unknown[] | undefined)).toHaveLength(2);

    const timeline = specs.find((s) => s.classes.includes('timeline'));
    expect((timeline?.meta?.nodes as unknown[] | undefined)).toHaveLength(2);
    expect((timeline?.meta?.axisBounds as { x: number; w: number } | undefined)?.x).toBeCloseTo(130, 0);
    expect((timeline?.meta?.axisBounds as { x: number; w: number } | undefined)?.w).toBeCloseTo(360, 0);

    const calc = specs.find((s) => s.classes.includes('calc'));
    const bars = calc?.meta?.bars as Array<{ segments: Array<{ kind: string; widthPct: number }> }> | undefined;
    expect(bars).toHaveLength(1);
    expect(bars?.[0].segments.map((s) => s.kind)).toEqual(['queue', 'build']);
    expect(bars?.[0].segments[0].widthPct).toBeCloseTo(40, 0);
  });
});

// A `.radar-legend` is measured as one text block and gets visibility:hidden
// before raster capture; its `.swatch` colour boxes inherit that hidden state and
// the generic decompose pass drops them. discoverLegendSwatches must still recover
// each swatch's box + own background colour so they can be painted as native rects.
const SWATCH_HTML = `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<style>
  * { box-sizing: border-box; }
  #stage { width: 1280px; height: 720px; position: relative; background: #fff; }
  .slide { position: absolute; inset: 0; visibility: hidden; padding: 40px; }
  .slide.current { visibility: visible; }
  .radar-legend { position: absolute; left: 100px; top: 300px; }
  .swatch { display: inline-block; width: 12px; height: 12px; }
  .swatch.target { background: rgb(36, 161, 72); }
  .swatch.current { background: rgb(15, 98, 254); }
</style>
</head>
<body>
<div id="stage">
  <section class="slide current" data-name="Swatch">
    <div class="radar-legend">
      <span class="swatch target"></span> Target<span class="swatch current"></span> Current
    </div>
  </section>
</div>
</body>
</html>`;

describe.skipIf(!browserAvailable)('discoverLegendSwatches', () => {
  let session: BrowserSession;
  let tmpDir: string;

  beforeAll(async () => {
    tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'html2pptx-swatch-'));
    fs.writeFileSync(path.join(tmpDir, 'swatch.html'), SWATCH_HTML);
    session = new BrowserSession();
    await session.launch();
    await session.page.goto(session.resolveDeckUrl('swatch.html', tmpDir), { waitUntil: 'domcontentloaded' });
  });

  afterAll(async () => {
    await session.close();
    fs.rmSync(tmpDir, { recursive: true, force: true });
  });

  it('recovers swatch colour boxes even when the legend is hidden by text exclusion', async () => {
    // Simulate the text-exclusion pass that hides the measured legend block.
    await session.page.evaluate(() => {
      const legend = document.querySelector('.radar-legend') as HTMLElement;
      legend.style.visibility = 'hidden';
    });

    const swatches = await discoverLegendSwatches(session.page);
    expect(swatches).toHaveLength(2);

    const target = swatches.find((s) => s.color.includes('36, 161, 72'));
    const current = swatches.find((s) => s.color.includes('15, 98, 254'));
    expect(target).toBeDefined();
    expect(current).toBeDefined();
    expect(target?.bounds.w).toBeCloseTo(12, 0);
    expect(target?.bounds.h).toBeCloseTo(12, 0);
    // The absolutely-positioned legend (left:100px) sits at stage x=100; padding
    // does not offset absolute children.
    expect(target?.bounds.x).toBeCloseTo(100, 0);
  });

  it('skips swatches the author hides with display:none', async () => {
    await session.page.evaluate(() => {
      document.querySelectorAll('.swatch').forEach((el) => {
        (el as HTMLElement).style.display = 'none';
      });
    });
    const swatches = await discoverLegendSwatches(session.page);
    expect(swatches).toHaveLength(0);
    await session.page.evaluate(() => {
      document.querySelectorAll('.swatch').forEach((el) => {
        (el as HTMLElement).style.display = '';
      });
    });
  });
});
