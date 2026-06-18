import type { MapperContext, MapperResult } from '../component-registry.js';

export interface SvgTextExclusion {
  selector: string;
  text: string;
}

/** Selectors for SVG text nodes that U4 measures as native overlays (AE2). */
export function svgTextExclusionSelectors(rootSelector: string): string[] {
  return [
    `${rootSelector} text`,
    `${rootSelector} .radar-label`,
  ];
}

/** Map inline SVG (radar chart, tile icons) — rasterize geometry, keep text native. */
export function mapSvgComponent(ctx: MapperContext): MapperResult {
  const { spec, shapeIdStart } = ctx;
  const isRadar = spec.classes.includes('radar') || spec.rootSelector.includes('radar');

  return {
    shapes: [],
    rasterizeSubtree: true,
    textExclusions: isRadar
      ? svgTextExclusionSelectors(spec.rootSelector)
      : [],
    nextShapeId: shapeIdStart,
  };
}
