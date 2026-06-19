import { buildSolidRoundRect } from '../../pptx/shapes.js';
import { boundsFromPx } from '../../pptx/sp-tree.js';
import { parseCssColor } from '../../text/textbox.js';
import type { MapperContext, MapperResult } from '../component-registry.js';
import { borderRadiusToCornerAdj } from './css-utils.js';
import { applyOuterShadow } from './shadow.js';

/** Filled-box descriptor collected from computed style (see collectBox in discovery). */
interface BoxMeta {
  fill: string;
  radius: number;
  boxShadow: string;
}

function boxFromMeta(meta: Record<string, unknown> | undefined): BoxMeta | undefined {
  if (!meta || typeof meta.box !== 'object' || meta.box === null) return undefined;
  return meta.box as BoxMeta;
}

/**
 * Map a `.takeaway` conclusion bar as a native solid roundRect (dark IBM-ink
 * fill + corner radius + outer shadow) instead of a resampled raster picture.
 * The tag label and body copy are measured + painted natively on top, so only
 * the background chrome is emitted here.
 */
export function mapTakeawayComponent(ctx: MapperContext): MapperResult {
  const { spec, shapeIdStart } = ctx;
  const box = boxFromMeta(spec.meta);
  if (!box) {
    return { shapes: [], nextShapeId: shapeIdStart };
  }

  const { r, g, b, alpha } = parseCssColor(box.fill);
  if (alpha < 0.05) {
    return { shapes: [], nextShapeId: shapeIdStart };
  }

  const cornerAdj = borderRadiusToCornerAdj(box.radius, spec.bounds.w, spec.bounds.h);
  const shape = buildSolidRoundRect(
    shapeIdStart,
    boundsFromPx(spec.bounds.x, spec.bounds.y, spec.bounds.w, spec.bounds.h),
    { r, g, b },
    {
      name: spec.dataName ? `Takeaway ${spec.dataName}` : 'Takeaway bar',
      cornerAdj: cornerAdj > 0 ? cornerAdj : undefined,
    },
  );

  if (box.boxShadow && box.boxShadow !== 'none') {
    applyOuterShadow(shape, box.boxShadow);
  }

  return {
    shapes: [shape],
    nextShapeId: shapeIdStart + 1,
  };
}
