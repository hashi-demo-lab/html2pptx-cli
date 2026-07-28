import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { A, NoNamespace, P, XAttribute, XElement } from 'openxmlsdkts';
import { PNG } from 'pngjs';
import sharp from 'sharp';
import {
  compareLayerImages,
  DEFAULT_MAX_DIFF_PIXEL_RATIO,
  DEFAULT_PER_LAYER_TIMEOUT_MS,
  cropPngToBounds,
  diffNativeFragment,
  normalizeCropSizes,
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

const diffGatedLayer: Layer = {
  ...mockLayer,
  id: 2,
  styles: {
    ...mockLayer.styles,
    boxShadow: '0 4px 8px rgba(0,0,0,0.2)',
  },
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

  it('crops a full-slide PNG to layer bounds', async () => {
    const full = solidPng(1280, 720, [0, 0, 0, 255]);
    const cropped = await cropPngToBounds(full, { x: 100, y: 80, width: 200, height: 120 });
    const meta = await sharp(cropped).metadata();
    expect(meta.width).toBe(200);
    expect(meta.height).toBe(120);
  });

  it('fails closed when reference and candidate dimensions differ', () => {
    const a = solidPng(100, 80, [255, 0, 0, 255]);
    const b = solidPng(100, 81, [255, 0, 0, 255]);
    const result = compareLayerImages(a, b);
    expect(result.pass).toBe(false);
    expect(result.diffPixelRatio).toBe(1);
  });

  it('normalizeCropSizes downscales a deviceScaleFactor reference to candidate size', async () => {
    // Browser reference cropped at DPR 3 vs native candidate at 1x: same content,
    // 3x the pixels. After normalization the crops compare clean.
    const reference = solidPng(150, 90, [10, 132, 255, 255]);
    const candidate = solidPng(50, 30, [10, 132, 255, 255]);
    const normalized = await normalizeCropSizes(reference, candidate);
    const refMeta = await sharp(normalized.reference).metadata();
    expect(refMeta.width).toBe(50);
    expect(refMeta.height).toBe(30);
    const result = compareLayerImages(normalized.reference, normalized.candidate);
    expect(result.pass).toBe(true);
    expect(result.diffPixelRatio).toBe(0);
  });

  it('normalizeCropSizes leaves equal-size crops untouched', async () => {
    const a = solidPng(40, 20, [255, 0, 0, 255]);
    const b = solidPng(40, 20, [0, 255, 0, 255]);
    const normalized = await normalizeCropSizes(a, b);
    expect(normalized.reference).toBe(a);
    expect(normalized.candidate).toBe(b);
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

    const result = await diffNativeFragment({} as never, diffGatedLayer, {} as never, tmpDir, {
      timeoutMs: 20,
      cache: false,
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

    const result = await diffNativeFragment({} as never, diffGatedLayer, {} as never, tmpDir, {
      timeoutMs: 30,
      cache: false,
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

    const result = await diffNativeFragment({} as never, diffGatedLayer, {} as never, tmpDir, {
      timeoutMs: DEFAULT_PER_LAYER_TIMEOUT_MS,
      cache: false,
    });

    expect(result.timedOut).toBeUndefined();
    expect(result.pass).toBe(true);
  });

  it('skips LibreOffice render for deterministic solid-rect layers', async () => {
    const result = await diffNativeFragment({} as never, mockLayer, {} as never, tmpDir, {
      timeoutMs: DEFAULT_PER_LAYER_TIMEOUT_MS,
      cache: false,
    });

    expect(result.pass).toBe(true);
    expect(result.diffPixelRatio).toBe(0);
    expect(writeThrowawaySlide).not.toHaveBeenCalled();
    expect(renderPptxToPngs).not.toHaveBeenCalled();
    expect(captureLayerReference).not.toHaveBeenCalled();
  });

  it('skips LibreOffice render on cache hit', async () => {
    const cacheDir = path.join(tmpDir, 'cache');
    const img = solidPng(50, 50, [255, 0, 0, 255]);
    vi.mocked(captureLayerReference).mockResolvedValue(img);

    vi.mocked(writeThrowawaySlide).mockResolvedValue(undefined);
    vi.mocked(renderPptxToPngs).mockResolvedValue([path.join(tmpDir, 'slide.png')]);
    await fs.writeFile(path.join(tmpDir, 'slide.png'), img);

    const fragment = new XElement(
      P.sp,
      new XElement(
        P.spPr,
        new XElement(
          A.solidFill,
          new XElement(A.srgbClr, new XAttribute(NoNamespace.val, 'FF0000')),
        ),
      ),
    );

    const first = await diffNativeFragment({} as never, diffGatedLayer, fragment, tmpDir, {
      timeoutMs: DEFAULT_PER_LAYER_TIMEOUT_MS,
      cacheDir,
    });
    expect(first.pass).toBe(true);
    expect(renderPptxToPngs).toHaveBeenCalledTimes(1);

    vi.mocked(renderPptxToPngs).mockClear();
    vi.mocked(writeThrowawaySlide).mockClear();

    const second = await diffNativeFragment({} as never, diffGatedLayer, fragment, tmpDir, {
      timeoutMs: DEFAULT_PER_LAYER_TIMEOUT_MS,
      cacheDir,
    });
    expect(second.pass).toBe(true);
    expect(renderPptxToPngs).not.toHaveBeenCalled();
    expect(writeThrowawaySlide).not.toHaveBeenCalled();
  });
});
