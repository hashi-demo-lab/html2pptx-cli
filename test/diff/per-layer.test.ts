import { describe, it, expect } from 'vitest';
import { PNG } from 'pngjs';
import {
  compareLayerImages,
  DEFAULT_MAX_DIFF_PIXEL_RATIO,
  cropPngToBounds,
} from '../../src/diff/per-layer.js';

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
