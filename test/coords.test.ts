import { describe, it, expect } from 'vitest';
import {
  SLIDE_WIDTH_EMU,
  SLIDE_HEIGHT_EMU,
  STAGE_WIDTH_PX,
  STAGE_HEIGHT_PX,
  pxToEmu,
  emuToPx,
  pxToFontSz,
  cssAngleToLinAng,
} from '../src/coords.js';

describe('coords', () => {
  it('maps stage width to slide width EMU', () => {
    expect(pxToEmu(STAGE_WIDTH_PX, 'x')).toBe(SLIDE_WIDTH_EMU);
  });

  it('maps stage height to slide height EMU', () => {
    expect(pxToEmu(STAGE_HEIGHT_PX, 'y')).toBe(SLIDE_HEIGHT_EMU);
  });

  it('round-trips px ↔ EMU on x axis', () => {
    const px = 640;
    const emu = pxToEmu(px, 'x');
    expect(emuToPx(emu, 'x')).toBeCloseTo(px, 0);
  });

  it('converts font size px to hundredths of point', () => {
    expect(pxToFontSz(16)).toBe(1200);
  });

  it('maps CSS 180deg (to bottom) to DrawingML angle', () => {
    expect(cssAngleToLinAng(180)).toBe(270 * 60_000);
  });
});
