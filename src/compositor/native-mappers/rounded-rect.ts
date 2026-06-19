import type { XElement } from 'openxmlsdkts';
import { boundsFromPx } from '../../pptx/sp-tree.js';
import { buildSolidRoundRect } from '../../pptx/shapes.js';
import { parseCssColor } from '../../text/textbox.js';
import type { Layer } from '../layer.js';
import { borderRadiusToCornerAdj, maxBorderRadiusPx } from './css-utils.js';

/** Build a native solid-fill roundRect from a decomposed layer, or null if unmappable. */
export function tryRoundedRectMapper(layer: Layer, shapeId: number): XElement | null {
  if (layer.typeHint !== 'solid-rect') return null;

  const bg = layer.styles.backgroundColor;
  if (!bg || bg === 'transparent' || bg === 'rgba(0, 0, 0, 0)') return null;

  const { r, g, b, alpha } = parseCssColor(bg);
  if (alpha < 0.05) return null;

  const { x, y, width, height } = layer.bounds;
  const cornerAdj = borderRadiusToCornerAdj(maxBorderRadiusPx(layer.styles), width, height);
  const bounds = boundsFromPx(x, y, width, height);

  return buildSolidRoundRect(shapeId, bounds, { r, g, b }, {
    name: `Layer ${layer.id}`,
    cornerAdj: cornerAdj > 0 ? cornerAdj : undefined,
    fillAlpha: alpha < 1 ? alpha : undefined,
  });
}
