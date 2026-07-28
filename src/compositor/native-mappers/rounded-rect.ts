import type { XElement } from 'openxmlsdkts';
import { boundsFromPx } from '../../pptx/sp-tree.js';
import { buildSolidRoundRect } from '../../pptx/shapes.js';
import { parseCssColor } from '../../text/textbox.js';
import type { Layer } from '../layer.js';
import { borderRadiusToCornerAdj, maxBorderRadiusPx, parseRingShadow } from './css-utils.js';

/**
 * Build the thin bar for a single-side accent border (callout pattern:
 * `border-left: 3px solid blue`). The bar covers the border strip of the
 * element's border-box, painted above the fill shape.
 */
export function tryAccentBarMapper(layer: Layer, shapeId: number): XElement | null {
  const accent = layer.styles.accentBorder;
  if (!accent) return null;

  const { r, g, b, alpha } = parseCssColor(accent.color);
  if (alpha < 0.05) return null;

  const { x, y, width, height } = layer.bounds;
  const w = accent.widthPx;
  const strip =
    accent.side === 'left' ? { x, y, width: w, height }
    : accent.side === 'right' ? { x: x + width - w, y, width: w, height }
    : accent.side === 'top' ? { x, y, width, height: w }
    : { x, y: y + height - w, width, height: w };

  return buildSolidRoundRect(shapeId, boundsFromPx(strip.x, strip.y, strip.width, strip.height), { r, g, b }, {
    name: `Layer ${layer.id} accent`,
    cornerAdj: 0,
    fillAlpha: alpha < 1 ? alpha : undefined,
  });
}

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

  const border = layer.styles.borderWidthPx && layer.styles.borderColor
    ? parseCssColor(layer.styles.borderColor)
    : null;

  // A CSS border maps to the stroke directly. Without one, a hairline shadow
  // ring (`[inset] 0 0 0 1px c` in the elevation tokens) IS the card's outline
  // — a:outerShdw can't express it, so carry it as the stroke instead.
  const ring = border ? null : parseRingShadow(layer.styles.boxShadow);

  return buildSolidRoundRect(shapeId, bounds, { r, g, b }, {
    name: `Layer ${layer.id}`,
    // Pass 0 through: omitting it means "use the preset default", not "square".
    cornerAdj,
    fillAlpha: alpha < 1 ? alpha : undefined,
    stroke: border && border.alpha >= 0.05
      ? {
        color: { r: border.r, g: border.g, b: border.b },
        widthPx: layer.styles.borderWidthPx as number,
        alpha: border.alpha < 1 ? border.alpha : undefined,
      }
      : ring
        ? {
          color: { r: ring.color.r, g: ring.color.g, b: ring.color.b },
          widthPx: ring.widthPx,
          alpha: ring.color.alpha < 1 ? ring.color.alpha : undefined,
        }
        : undefined,
  });
}
