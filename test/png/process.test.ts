import { describe, it, expect } from 'vitest';
import { PNG } from 'pngjs';
import { cropPng, scalePngNearest } from '../../src/png/process.js';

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

describe('sharp PNG process', () => {
  it('crops a region from a PNG buffer', async () => {
    const full = solidPng(10, 10, [255, 0, 0, 255]);
    const cropped = await cropPng(full, 2, 3, 4, 5);
    const png = PNG.sync.read(cropped);
    expect(png.width).toBe(4);
    expect(png.height).toBe(5);
  });

  it('nearest-neighbor scales PNG dimensions', async () => {
    const src = solidPng(4, 2, [0, 128, 255, 255]);
    const scaled = await scalePngNearest(src, 2);
    const png = PNG.sync.read(scaled);
    expect(png.width).toBe(8);
    expect(png.height).toBe(4);
  });
});
