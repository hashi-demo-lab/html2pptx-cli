import { buildLinearGradientRoundRect, buildSolidRoundRect } from '../../pptx/shapes.js';
import { boundsFromPx } from '../../pptx/sp-tree.js';
import type { MapperContext, MapperResult, PxBounds } from '../component-registry.js';

export interface TimelineNode {
  index: string;
  leftPct: number;
  pillarClass?: string;
  bounds: PxBounds;
}

const PILLAR_COLORS: Record<string, { r: number; g: number; b: number }> = {
  'pillar-automation': { r: 15, g: 98, b: 254 },
  'pillar-security': { r: 218, g: 30, b: 40 },
  'pillar-lifecycle': { r: 0, g: 125, b: 121 },
  'pillar-operations': { r: 25, g: 128, b: 56 },
};

function pillarColor(classes: string[]): { r: number; g: number; b: number } {
  for (const key of Object.keys(PILLAR_COLORS)) {
    if (classes.includes(key)) return PILLAR_COLORS[key];
  }
  return PILLAR_COLORS['pillar-automation'];
}

function nodesFromMeta(meta: Record<string, unknown> | undefined): TimelineNode[] {
  if (!meta || !Array.isArray(meta.nodes)) return [];
  return meta.nodes as TimelineNode[];
}

/** Map `.timeline` — gradient spine (native attempt), roundRect nodes, raster connector stems. */
export function mapTimelineComponent(ctx: MapperContext): MapperResult {
  const { spec, shapeIdStart } = ctx;
  const shapes = [];
  let nextId = shapeIdStart;

  const axisBounds = (spec.meta?.axisBounds as PxBounds | undefined) ?? {
    x: spec.bounds.x + 30,
    y: spec.bounds.y + 26,
    w: Math.max(0, spec.bounds.w - 60),
    h: 3,
  };

  shapes.push(
    buildLinearGradientRoundRect(
      nextId,
      boundsFromPx(axisBounds.x, axisBounds.y, axisBounds.w, axisBounds.h),
      [
        { pos: 0, color: { r: 15, g: 98, b: 254 } },
        { pos: 72_000, color: { r: 15, g: 98, b: 254 } },
        { pos: 100_000, color: { r: 224, g: 224, b: 224 } },
      ],
      90,
      { name: 'Timeline spine', cornerAdj: 0 },
    ),
  );
  nextId += 1;

  const nodes = nodesFromMeta(spec.meta);
  for (const node of nodes) {
    const fill = pillarColor(node.pillarClass ? [node.pillarClass] : []);
    shapes.push(
      buildSolidRoundRect(
        nextId,
        boundsFromPx(node.bounds.x, node.bounds.y, node.bounds.w, node.bounds.h),
        fill,
        { name: `Timeline node ${node.index}`, cornerAdj: 50000 },
      ),
    );
    nextId += 1;
  }

  return {
    shapes,
    rasterizeSubtree: true,
    textExclusions: [
      `${spec.rootSelector} .tl-tick span`,
      `${spec.rootSelector} .tl-card`,
      `${spec.rootSelector} .tl-node`,
    ],
    nextShapeId: Math.ceil(nextId),
  };
}
