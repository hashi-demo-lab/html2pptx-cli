import type { Layer, LayerTypeHint } from '../compositor/layer.js';

/** Native mappers whose OOXML output is stable enough to skip the LO visual oracle. */
export const DETERMINISTIC_LAYER_TYPE_HINTS: ReadonlySet<LayerTypeHint> = new Set([
  'solid-rect',
  'linear-gradient',
]);

/**
 * Layers mapped by {@link DETERMINISTIC_LAYER_TYPE_HINTS} without outer shadow.
 * Shadow rendering varies between Chromium and LibreOffice, so shadowed layers still diff.
 */
export function isDeterministicNativeLayer(layer: Layer): boolean {
  if (!DETERMINISTIC_LAYER_TYPE_HINTS.has(layer.typeHint)) {
    return false;
  }
  return !layer.styles.boxShadow || layer.styles.boxShadow === 'none';
}

export function shouldSkipLayerDiff(layer: Layer): boolean {
  return isDeterministicNativeLayer(layer);
}
