import { describe, it, expect } from 'vitest';
import { clipStagePng } from '../src/browser/capture.js';
import { PNG } from 'pngjs';

function solidPng(width: number, height: number): Buffer {
  const png = new PNG({ width, height });
  png.data.fill(255);
  return PNG.sync.write(png);
}

describe('clipStagePng', () => {
  it('crops without re-screenshotting when given a full-stage buffer', async () => {
    const full = solidPng(1280, 720);
    const clipped = await clipStagePng(full, { x: 10, y: 20, width: 100, height: 50 });
    const png = PNG.sync.read(clipped);
    expect(png.width).toBe(100);
    expect(png.height).toBe(50);
  });
});
