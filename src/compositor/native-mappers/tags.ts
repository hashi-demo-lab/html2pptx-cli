import { buildSolidRoundRect } from '../../pptx/shapes.js';
import { boundsFromPx } from '../../pptx/sp-tree.js';
import type { MapperContext, MapperResult } from '../component-registry.js';

/** Sample deck pillar / status tag palette (IBM Carbon tokens). */
export const TAG_PALETTE: Record<string, { r: number; g: number; b: number }> = {
  'tag-error': { r: 255, g: 215, b: 217 },
  'tag-warning': { r: 253, g: 243, b: 196 },
  // .tag-info { background: var(--cds-layer-02) } = #E0E0E0. Must stay distinct
  // from the guard-card fill (#F4F4F4) so the status chip is visible.
  'tag-info': { r: 224, g: 224, b: 224 },
  'tag-automation': { r: 237, g: 245, b: 255 },
  'tag-quality': { r: 237, g: 232, b: 255 },
  'tag-security': { r: 255, g: 215, b: 217 },
  'tag-lifecycle': { r: 217, g: 251, b: 251 },
  'tag-operations': { r: 222, g: 251, b: 230 },
  'phase-tag': { r: 237, g: 245, b: 255 },
  'calc-tag': { r: 253, g: 243, b: 196 },
  'calc-tag-after': { r: 237, g: 245, b: 255 },
  // .calc-tag.demand is var(--cds-layer-02) in CSS, but on slide 21 the rendered
  // chip matches #F4F4F4 more closely than #E0E0E0 (E0E0E0 regressed the diff
  // 3.29->3.39%), so keep the lighter value here.
  'calc-tag-demand': { r: 244, g: 244, b: 244 },
};

function resolveTagFill(classes: string[]): { r: number; g: number; b: number } {
  if (classes.includes('after')) return TAG_PALETTE['calc-tag-after'];
  if (classes.includes('demand')) return TAG_PALETTE['calc-tag-demand'];
  for (const cls of classes) {
    if (TAG_PALETTE[cls]) return TAG_PALETTE[cls];
  }
  return TAG_PALETTE['tag-info'];
}

/** Map `.tag`, `.phase-tag`, `.calc-tag` pills as native roundRect chrome (text via U4). */
export function mapTagComponent(ctx: MapperContext): MapperResult {
  const { spec, shapeIdStart } = ctx;
  const fill = resolveTagFill(spec.classes);
  const shape = buildSolidRoundRect(
    shapeIdStart,
    boundsFromPx(spec.bounds.x, spec.bounds.y, spec.bounds.w, spec.bounds.h),
    fill,
    { name: spec.dataName ? `Tag ${spec.dataName}` : 'Tag pill', cornerAdj: 16667 },
  );

  return {
    shapes: [shape],
    nextShapeId: shapeIdStart + 1,
  };
}
