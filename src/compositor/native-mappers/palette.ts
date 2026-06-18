/** Shared IBM Carbon pillar token → RGB palette for native component mappers. */

export interface PaletteRgb {
  r: number;
  g: number;
  b: number;
}

/**
 * Base pillar token → color map shared by timeline nodes and grid card accents.
 * Both consumers use the identical token→value mapping; derived constants below
 * keep call sites self-documenting about intent (fill vs. top border).
 */
export const PILLAR_COLORS: Record<string, PaletteRgb> = {
  'pillar-automation': { r: 15, g: 98, b: 254 },
  'pillar-security': { r: 218, g: 30, b: 40 },
  'pillar-lifecycle': { r: 0, g: 125, b: 121 },
  'pillar-operations': { r: 25, g: 128, b: 56 },
};

/** Timeline node fill color per pillar. */
export const PILLAR_FILL = PILLAR_COLORS;

/** Grid card top-border accent color per pillar. */
export const PILLAR_BORDER = PILLAR_COLORS;
