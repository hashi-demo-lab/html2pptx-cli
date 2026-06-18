import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { PNG } from 'pngjs';
import {
  compareLayerImages,
  DEFAULT_MAX_DIFF_PIXEL_RATIO,
  DEFAULT_PER_LAYER_TIMEOUT_MS,
  cropPngToBounds,
  diffNativeFragment,
  withTimeout,
} from '../../src/diff/per-layer.js';

vi.mock('../../src/pptx/throwaway-slide.js', () => ({
  writeThrowawaySlide: vi.fn(),
}));
vi.mock('../../src/render/pptx-to-png.js', () => ({
  isRendererAvailable: vi.fn(),
  renderPptxToPngs: vi.fn(),
}));
vi.mock('../../src/compositor/raster.js', () => ({
  captureLayerReference: vi.fn(),
}));

import { writeThrowawaySlide } from '../../src/pptx/throwaway-slide.js';
import { isRendererAvailable, renderPptxToPngs } from '../../src/render/pptx-to-png.js';
import { captureLayerReference } from '../../src/compositor/raster.js';
import type { Layer } from '../../src/compositor/layer.js';

function solidPng(width: number, height: number, rgba: [number, number, number, number]): Buffer {
  const png = new PNG({ width, height });
  for (let i = 0; i < png.data.length; i += 4) {
    png.data[i] = rgba[0];
    png.data[i + 1] = rgba[1];
    png.data[i + 2] = rgba[2];
    png.data[i + 3] = rgba[3];
  }
  return PNG.sync.write(png);
}

const mockLayer: Layer = {
  id: 1,
  bounds: { x: 0, y: 0, width: 50, height: 50 },
  zIndex: 0,
  typeHint: 'solid-rect',
  styles: {
    backgroundColor: 'rgb(255,0,0)',
    backgroundImage: 'none',
    borderTopLeftRadius: '0px',
    borderTopRightRadius: '0px',
    borderBottomLeftRadius: '0px',
    borderBottomRightRadius: '0px',
    boxShadow: 'none',
    opacity: 1,
  },
  tagName: 'DIV',
  path: 'section.card',
};

describe('per-layer diff', () => {
  it('passes identical crops at default KTD13 threshold', () => {
    const img = solidPng(100, 80, [200, 50, 50, 255]);
    const result = compareLayerImages(img, img);
    expect(result.pass).toBe(true);
    expect(result.diffPixels).toBe(0);
    expect(result.diffPixelRatio).toBe(0);
  });

  it('fails when images differ beyond maxDiffPixelRatio', () => {
    const a = solidPng(50, 50, [255, 0, 0, 255]);
    const b = solidPng(50, 50, [0, 0, 255, 255]);
    const result = compareLayerImages(a, b, { maxDiffPixelRatio: DEFAULT_MAX_DIFF_PIXEL_RATIO });
    expect(result.pass).toBe(false);
    expect(result.diffPixelRatio).toBeGreaterThan(DEFAULT_MAX_DIFF_PIXEL_RATIO);
  });

  it('crops a full-slide PNG to layer bounds', () => {
    const full = solidPng(1280, 720, [0, 0, 0, 255]);
    const cropped = cropPngToBounds(full, { x: 100, y: 80, width: 200, height: 120 });
    const png = PNG.sync.read(cropped);
    expect(png.width).toBe(200);
    expect(png.height).toBe(120);
  });

  it('fails closed when reference and candidate dimensions differ', () => {
    const a = solidPng(100, 80, [255, 0, 0, 255]);
    const b = solidPng(100, 81, [255, 0, 0, 255]);
    const result = compareLayerImages(a, b);
    expect(result.pass).toBe(false);
    expect(result.diffPixelRatio).toBe(1);
  });
});

describe('withTimeout', () => {
  it('returns timedOut when deadline is zero', async () => {
    const outcome = await withTimeout(new Promise<string>((resolve) => resolve('ok')), 0);
    expect(outcome.timedOut).toBe(true);
    expect(outcome.value).toBeUndefined();
  });

  it('resolves before timeout', async () => {
    const outcome = await withTimeout(Promise.resolve('done'), 1000);
    expect(outcome.timedOut).toBe(false);
    expect(outcome.value).toBe('done');
  });
});

describe('diffNativeFragment timeouts', () => {
  let tmpDir: string;

  beforeEach(async () => {
    tmpDir = await fs.mkdtemp(path.join(os.tmpdir(), 'html2pptx-perlayer-'));
    vi.mocked(isRendererAvailable).mockResolvedValue(true);
  });

  afterEach(async () => {
    await fs.rm(tmpDir, { recursive: true, force: true });
    vi.clearAllMocks();
  });

  it('times out during writeThrowawaySlide', async () => {
    vi.mocked(writeThrowawaySlide).mockImplementation(
      () => new Promise(() => {}),
    );

    const result = await diffNativeFragment({} as never, mockLayer, {} as never, tmpDir, {
      timeoutMs: 20,
    });

    expect(result.timedOut).toBe(true);
    expect(result.pass).toBe(false);
    expect(renderPptxToPngs).not.toHaveBeenCalled();
  });

  it('times out during renderPptxToPngs', async () => {
    vi.mocked(writeThrowawaySlide).mockResolvedValue(undefined);
    vi.mocked(renderPptxToPngs).mockImplementation(
      () => new Promise(() => {}),
    );

    const result = await diffNativeFragment({} as never, mockLayer, {} as never, tmpDir, {
      timeoutMs: 30,
    });

    expect(result.timedOut).toBe(true);
    expect(captureLayerReference).not.toHaveBeenCalled();
  });

  it('completes compare within total layer budget', async () => {
    const img = solidPng(50, 50, [255, 0, 0, 255]);
    vi.mocked(writeThrowawaySlide).mockResolvedValue(undefined);
    vi.mocked(renderPptxToPngs).mockResolvedValue([path.join(tmpDir, 'slide.png')]);
    await fs.writeFile(path.join(tmpDir, 'slide.png'), img);
    vi.mocked(captureLayerReference).mockResolvedValue(img);

    const result = await diffNativeFragment({} as never, mockLayer, {} as never, tmpDir, {
      timeoutMs: DEFAULT_PER_LAYER_TIMEOUT_MS,
    });

    expect(result.timedOut).toBeUndefined();
    expect(result.pass).toBe(true);
  });
});
