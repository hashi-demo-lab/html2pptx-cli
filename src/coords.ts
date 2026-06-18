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

/**
 * CSS linear-gradient angle → DrawingML a:lin@ang.
 *
 * CSS: 0deg = to top (up), increasing clockwise.
 * DrawingML a:lin@ang: direction of the gradient vector measured CLOCKWISE
 * from +x in a y-DOWN (screen) coordinate system, in units of 1/60000 deg.
 *
 * Mapping: CSS "to top" (0deg) points up; in y-down space the gradient vector
 * points down-ward by default, so we subtract 90deg to align the two clockwise
 * frames. e.g. CSS 90deg (to right) → 0; CSS 180deg (to bottom) → 90° → 5_400_000.
 */
export function cssAngleToLinAng(cssDeg: number): number {
  const ooxmlDeg = (((cssDeg - 90) % 360) + 360) % 360;
  return Math.round(ooxmlDeg * 60_000);
}
