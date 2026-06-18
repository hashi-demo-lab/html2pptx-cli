/** CSS-pixel bounds relative to #stage origin. */
export interface LayerBounds {
  x: number;
  y: number;
  width: number;
  height: number;
}

export type LayerTypeHint = 'linear-gradient' | 'solid-rect' | 'shadow' | 'complex';

/** Computed styles captured at decomposition time. */
export interface LayerStyles {
  backgroundColor: string;
  backgroundImage: string;
  borderTopLeftRadius: string;
  borderTopRightRadius: string;
  borderBottomLeftRadius: string;
  borderBottomRightRadius: string;
  boxShadow: string;
  opacity: number;
}

export interface Layer {
  /** Stable paint order index (back → front). */
  id: number;
  bounds: LayerBounds;
  zIndex: number;
  typeHint: LayerTypeHint;
  styles: LayerStyles;
  tagName: string;
  /** Debug path (e.g. section.card:nth-child(2)) */
  path: string;
  /** Exact DOM selector for the element that produced this layer, when available. */
  sourceSelector?: string;
  /** Pseudo-element represented by this layer. */
  pseudo?: '::before' | '::after';
}

/** Minimum layer dimension (px) to emit. */
export const MIN_LAYER_SIZE_PX = 1;
