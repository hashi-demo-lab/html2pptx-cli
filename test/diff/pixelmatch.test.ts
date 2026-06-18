import { describe, it, expect } from 'vitest';
import { PNG } from 'pngjs';
import {
  comparePngBuffers,
  DEFAULT_MAX_DIFF_PIXEL_RATIO,
  DEFAULT_PIXELMATCH_THRESHOLD,
} from '../../src/diff/full-slide.js';

function solidPng(width: number, height: number, r: number, g: number, b: number): Buffer {
  const png = new PNG({ width, height });
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      const idx = (width * y + x) << 2;
      png.data[idx] = r;
      png.data[idx + 1] = g;
      png.data[idx + 2] = b;
      png.data[idx + 3] = 255;
    }
  }
  return PNG.sync.write(png);
}

function offsetPng(source: Buffer, dx: number, dy: number): Buffer {
  const src = PNG.sync.read(source);
  const dst = new PNG({ width: src.width, height: src.height });
  dst.data.fill(0);

  for (let y = 0; y < src.height; y++) {
    for (let x = 0; x < src.width; x++) {
      const srcIdx = (src.width * y + x) << 2;
      const dstX = x + dx;
      const dstY = y + dy;
      if (dstX < 0 || dstY < 0 || dstX >= src.width || dstY >= src.height) continue;
      const dstIdx = (src.width * dstY + dstX) << 2;
      dst.data[dstIdx] = src.data[srcIdx];
      dst.data[dstIdx + 1] = src.data[srcIdx + 1];
      dst.data[dstIdx + 2] = src.data[srcIdx + 2];
      dst.data[dstIdx + 3] = src.data[srcIdx + 3];
    }
  }

  return PNG.sync.write(dst);
}

describe('pixelmatch comparePngBuffers', () => {
  it('identical PNGs produce 0 diff pixels at threshold 0.1', () => {
    const png = solidPng(128, 72, 40, 80, 120);
    const result = comparePngBuffers(png, png, {
      threshold: DEFAULT_PIXELMATCH_THRESHOLD,
      maxDiffPixelRatio: DEFAULT_MAX_DIFF_PIXEL_RATIO,
    });

    expect(result.diffPixels).toBe(0);
    expect(result.diffPixelRatio).toBe(0);
    expect(result.pass).toBe(true);
  });

  it('single-pixel change fails at tight ratio but passes at looser ratio', () => {
    const base = solidPng(10, 10, 200, 200, 200);
    const mutated = PNG.sync.read(base);
    mutated.data[0] = 0;
    const actual = PNG.sync.write(mutated);

    const tight = comparePngBuffers(base, actual, {
      threshold: DEFAULT_PIXELMATCH_THRESHOLD,
      maxDiffPixelRatio: 0.005,
    });
    const loose = comparePngBuffers(base, actual, {
      threshold: DEFAULT_PIXELMATCH_THRESHOLD,
      maxDiffPixelRatio: 0.02,
    });

    expect(tight.diffPixels).toBe(1);
    expect(tight.diffPixelRatio).toBeCloseTo(0.01, 5);
    expect(tight.pass).toBe(false);
    expect(loose.pass).toBe(true);
  });

  it('1px offset fails default ratio but passes a looser gate', () => {
    const base = solidPng(32, 32, 10, 120, 200);
    const shifted = offsetPng(base, 1, 0);

    const strict = comparePngBuffers(base, shifted, {
      threshold: DEFAULT_PIXELMATCH_THRESHOLD,
      maxDiffPixelRatio: DEFAULT_MAX_DIFF_PIXEL_RATIO,
    });
    const tolerant = comparePngBuffers(base, shifted, {
      threshold: DEFAULT_PIXELMATCH_THRESHOLD,
      maxDiffPixelRatio: 0.2,
    });

    expect(strict.diffPixels).toBeGreaterThan(0);
    expect(strict.pass).toBe(false);
    expect(tolerant.pass).toBe(true);
  });

  it('writes a diff image when includeDiffImage is true', () => {
    const base = solidPng(8, 8, 255, 0, 0);
    const other = solidPng(8, 8, 0, 0, 255);

    const result = comparePngBuffers(base, other, { includeDiffImage: true });
    expect(result.diffPng).toBeDefined();
    expect(result.diffPng!.length).toBeGreaterThan(0);
  });
});
