/** Standard 16:9 slide dimensions in EMU (English Metric Units) */
export const SLIDE_WIDTH_EMU = 12_192_000;
export const SLIDE_HEIGHT_EMU = 6_858_000;

/** HTML stage dimensions in CSS pixels (deck contract) */
export const STAGE_WIDTH_PX = 1280;
export const STAGE_HEIGHT_PX = 720;

/** Slide dimensions in inches */
export const SLIDE_WIDTH_IN = 13.333;
export const SLIDE_HEIGHT_IN = 7.5;

/** Convert CSS px to EMU using linear scale from stage dimensions */
export function pxToEmu(px: number, axis: 'x' | 'y' | 'size' = 'x'): number {
  if (axis === 'y') {
    return Math.round((px / STAGE_HEIGHT_PX) * SLIDE_HEIGHT_EMU);
  }
  return Math.round((px / STAGE_WIDTH_PX) * SLIDE_WIDTH_EMU);
}

/** Convert EMU back to CSS px */
export function emuToPx(emu: number, axis: 'x' | 'y' = 'x'): number {
  if (axis === 'y') {
    return (emu / SLIDE_HEIGHT_EMU) * STAGE_HEIGHT_PX;
  }
  return (emu / SLIDE_WIDTH_EMU) * STAGE_WIDTH_PX;
}

/** CSS font-size px → PowerPoint sz (hundredths of a point) */
export function pxToFontSz(px: number): number {
  return Math.round(px * 0.75 * 100);
}

/** CSS linear-gradient angle (deg, 0=to top) → DrawingML a:lin@ang (1/60000 deg, CCW from +X) */
export function cssAngleToLinAng(cssDeg: number): number {
  // CSS: 0deg = to top (up), clockwise positive
  // DrawingML: 0 = left-to-right, counter-clockwise positive
  const normalized = ((cssDeg % 360) + 360) % 360;
  const ooxmlDeg = (90 - normalized + 360) % 360;
  return Math.round(ooxmlDeg * 60_000);
}
