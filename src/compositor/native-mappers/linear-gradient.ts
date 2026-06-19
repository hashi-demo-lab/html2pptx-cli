import type { XElement } from 'openxmlsdkts';
import { boundsFromPx } from '../../pptx/sp-tree.js';
import { buildLinearGradientRoundRect } from '../../pptx/shapes.js';
import type { Layer } from '../layer.js';
import { borderRadiusToCornerAdj, maxBorderRadiusPx, parseLinearGradient } from './css-utils.js';

/** Build a native linear gradFill roundRect from a decomposed layer, or null if unmappable. */
export function tryLinearGradientMapper(layer: Layer, shapeId: number): XElement | null {
  if (layer.typeHint !== 'linear-gradient') return null;

  const parsed = parseLinearGradient(layer.styles.backgroundImage);
  if (!parsed || parsed.stops.length < 2) return null;

  const { x, y, width, height } = layer.bounds;
  const cornerAdj = borderRadiusToCornerAdj(maxBorderRadiusPx(layer.styles), width, height);
  const bounds = boundsFromPx(x, y, width, height);

  const stops = parsed.stops.map((stop) => ({
    pos: stop.pos,
    color: stop.color,
    alpha: stop.alpha,
  }));

  return buildLinearGradientRoundRect(
    shapeId,
    bounds,
    stops,
    parsed.angleDeg,
    {
      name: `Layer ${layer.id}`,
      cornerAdj: cornerAdj > 0 ? cornerAdj : undefined,
    },
  );
}
