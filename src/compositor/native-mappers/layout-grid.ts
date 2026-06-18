import { buildSolidRoundRect } from '../../pptx/shapes.js';
import { boundsFromPx } from '../../pptx/sp-tree.js';
import type { MapperContext, MapperResult, PxBounds } from '../component-registry.js';

export interface GridCardBounds {
  selector: string;
  bounds: PxBounds;
  classes: string[];
}

export interface CalcBarSegment {
  label: string;
  segments: Array<{ kind: string; widthPct: number; color: string }>;
  bounds: PxBounds;
}

const CARD_FILL = { r: 244, g: 244, b: 244 };
const SEGMENT_COLORS: Record<string, { r: number; g: number; b: number }> = {
  queue: { r: 255, g: 217, b: 190 },
  build: { r: 255, g: 131, b: 43 },
  run: { r: 15, g: 98, b: 254 },
  design: { r: 69, g: 137, b: 255 },
  pr: { r: 166, g: 200, b: 255 },
};

const PILLAR_TOP_BORDER: Record<string, { r: number; g: number; b: number }> = {
  'pillar-automation': { r: 15, g: 98, b: 254 },
  'pillar-security': { r: 218, g: 30, b: 40 },
  'pillar-lifecycle': { r: 0, g: 125, b: 121 },
  'pillar-operations': { r: 25, g: 128, b: 56 },
};

function cardsFromMeta(meta: Record<string, unknown> | undefined): GridCardBounds[] {
  if (!meta || !Array.isArray(meta.cards)) return [];
  return meta.cards as GridCardBounds[];
}

function calcBarsFromMeta(meta: Record<string, unknown> | undefined): CalcBarSegment[] {
  if (!meta || !Array.isArray(meta.bars)) return [];
  return meta.bars as CalcBarSegment[];
}

function appendCardShapes(
  cards: GridCardBounds[],
  shapeIdStart: number,
  namePrefix: string,
): { shapes: ReturnType<typeof buildSolidRoundRect>[]; nextId: number } {
  const shapes = [];
  let nextId = shapeIdStart;
  for (const card of cards) {
    const fill = card.classes.some((c) => c.startsWith('pillar-'))
      ? { r: 255, g: 255, b: 255 }
      : CARD_FILL;
    shapes.push(
      buildSolidRoundRect(
        nextId,
        boundsFromPx(card.bounds.x, card.bounds.y, card.bounds.w, card.bounds.h),
        fill,
        { name: `${namePrefix} ${card.selector}`, cornerAdj: 16667 },
      ),
    );
    const pillar = card.classes.find((c) => PILLAR_TOP_BORDER[c]);
    if (pillar) {
      shapes.push(
        buildSolidRoundRect(
          nextId + 1,
          boundsFromPx(card.bounds.x, card.bounds.y, card.bounds.w, 3),
          PILLAR_TOP_BORDER[pillar],
          { name: `${namePrefix} accent ${card.selector}` },
        ),
      );
      nextId += 2;
    } else {
      nextId += 1;
    }
  }
  return { shapes, nextId };
}

function appendCalcBarShapes(
  bars: CalcBarSegment[],
  shapeIdStart: number,
): { shapes: ReturnType<typeof buildSolidRoundRect>[]; nextId: number } {
  const shapes = [];
  let nextId = shapeIdStart;
  for (const bar of bars) {
    let offsetX = bar.bounds.x;
    const trackW = bar.bounds.w;
    for (const seg of bar.segments) {
      const segW = (seg.widthPct / 100) * trackW;
      const color = SEGMENT_COLORS[seg.kind] ?? { r: 224, g: 224, b: 224 };
      shapes.push(
        buildSolidRoundRect(
          nextId,
          boundsFromPx(offsetX, bar.bounds.y, segW, bar.bounds.h),
          color,
          { name: `Calc bar ${bar.label} ${seg.kind}` },
        ),
      );
      offsetX += segW;
      nextId += 1;
    }
  }
  return { shapes, nextId };
}

/** Map multi-column grids, process flow, roadmap, and calculator bars (static default state). */
export function mapLayoutGrid(ctx: MapperContext): MapperResult {
  const { spec, shapeIdStart } = ctx;
  const shapes = [];
  let nextId = shapeIdStart;

  const cards = cardsFromMeta(spec.meta);
  if (cards.length > 0) {
    const cardResult = appendCardShapes(cards, nextId, spec.id);
    shapes.push(...cardResult.shapes);
    nextId = cardResult.nextId;
  }

  const isCalculator = spec.classes.includes('calc');
  const bars = isCalculator ? calcBarsFromMeta(spec.meta) : [];
  if (bars.length > 0) {
    const barResult = appendCalcBarShapes(bars, nextId);
    shapes.push(...barResult.shapes);
    nextId = barResult.nextId;
  }

  return {
    shapes,
    rasterizeSubtree: isCalculator && bars.length === 0,
    textExclusions: isCalculator
      ? [`${spec.rootSelector} output`, `${spec.rootSelector} .cbar-val`, `${spec.rootSelector} .cres`]
      : undefined,
    nextShapeId: nextId,
  };
}
