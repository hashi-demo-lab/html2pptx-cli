import { describe, it, expect, beforeAll, afterAll } from 'vitest';
import fs from 'node:fs';
import path from 'node:path';
import os from 'node:os';
import { BrowserSession } from '../../src/browser/context.js';
import { discoverComponents, selectorsForSpecs } from '../../src/compositor/component-discovery.js';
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
