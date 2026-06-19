import type { XElement } from 'openxmlsdkts';
import type { EmuBounds } from '../pptx/shapes.js';
import type { TextBoxOptions } from '../pptx/sp-tree.js';
import { mapLayoutGrid } from './native-mappers/layout-grid.js';
import { mapSvgComponent } from './native-mappers/svg.js';
import { mapTableComponent } from './native-mappers/table.js';
import { mapTagComponent } from './native-mappers/tags.js';
import { mapTakeawayComponent } from './native-mappers/takeaway.js';
import { mapTimelineComponent } from './native-mappers/timeline.js';

/** How a matched component should be exported. */
export type MapperStrategy = 'native' | 'raster' | 'hybrid';

export interface PxBounds {
  x: number;
  y: number;
  w: number;
  h: number;
}

/** DOM snapshot for a component root — produced by decompose/assemble page.evaluate. */
export interface ComponentSpec {
  id: string;
  rootSelector: string;
  /** Exact selector for this component instance. Defaults to rootSelector for older tests/specs. */
  sourceSelector?: string;
  bounds: PxBounds;
  classes: string[];
  tagName: string;
  dataName?: string;
  meta?: Record<string, unknown>;
}

export interface MapperContext {
  spec: ComponentSpec;
  shapeIdStart: number;
}

export interface MapperResult {
  shapes: XElement[];
  /**
   * Text boxes that must paint above all component shapes (e.g. a pill label
   * over its background roundRect). Routed through the deferred-text band so
   * they flush last, like U4 freestanding runs.
   */
  deferredTextBoxes?: Array<{ bounds: EmuBounds; options: TextBoxOptions }>;
  /** When true, capture the component subtree as raster (text exclusions still apply). */
  rasterizeSubtree?: boolean;
  /** CSS selectors whose text must stay native and be hidden before raster capture. */
  textExclusions?: string[];
  /** Prefer raster even when native shapes were emitted (hybrid fallback). */
  preferRasterFallback?: boolean;
  /** Keep native output even when the visual diff gate would otherwise rasterize. */
  preserveNativeOnRasterFallback?: boolean;
  nextShapeId: number;
}

export type ComponentMapperFn = (ctx: MapperContext) => MapperResult;

export interface RegistryEntry {
  id: string;
  /** Single class token or regex tested against the element class list. */
  classPattern: string | RegExp;
  tagName?: string;
  strategy: MapperStrategy;
  mapper: ComponentMapperFn;
}

const EMPTY_RESULT = (startId: number): MapperResult => ({
  shapes: [],
  nextShapeId: startId,
});

/** Sample deck component catalog → mapper strategies (origin inventory). */
export const COMPONENT_REGISTRY: RegistryEntry[] = [
  {
    id: 'data-table',
    classPattern: 'data-table',
    tagName: 'TABLE',
    strategy: 'hybrid',
    mapper: mapTableComponent,
  },
  {
    id: 'matrix-table',
    classPattern: /^matrix$/,
    tagName: 'TABLE',
    strategy: 'hybrid',
    mapper: mapTableComponent,
  },
  {
    id: 'radar-svg',
    classPattern: /^radar$/,
    tagName: 'SVG',
    strategy: 'hybrid',
    mapper: mapSvgComponent,
  },
  {
    id: 'inline-svg',
    classPattern: 'tile-ic',
    strategy: 'hybrid',
    mapper: mapSvgComponent,
  },
  {
    id: 'timeline',
    classPattern: 'timeline',
    strategy: 'hybrid',
    mapper: mapTimelineComponent,
  },
  {
    id: 'tag-pill',
    classPattern: /^tag$/,
    strategy: 'native',
    mapper: mapTagComponent,
  },
  {
    id: 'phase-tag',
    classPattern: 'phase-tag',
    strategy: 'native',
    mapper: mapTagComponent,
  },
  {
    id: 'calc-tag',
    classPattern: 'calc-tag',
    strategy: 'native',
    mapper: mapTagComponent,
  },
  {
    id: 'layout-quad',
    classPattern: 'quad',
    strategy: 'native',
    mapper: mapLayoutGrid,
  },
  {
    id: 'layout-guard-grid',
    classPattern: 'guard-grid',
    strategy: 'native',
    mapper: mapLayoutGrid,
  },
  {
    id: 'layout-score-row',
    classPattern: 'score-row',
    strategy: 'native',
    mapper: mapLayoutGrid,
  },
  {
    id: 'layout-gap-map',
    classPattern: 'gap-map',
    strategy: 'native',
    mapper: mapLayoutGrid,
  },
  {
    id: 'layout-process-flow',
    classPattern: 'process-flow',
    strategy: 'native',
    mapper: mapLayoutGrid,
  },
  {
    id: 'layout-roadmap',
    classPattern: 'roadmap-grid',
    strategy: 'native',
    mapper: mapLayoutGrid,
  },
  {
    id: 'layout-stat-cols',
    classPattern: 'stat-cols',
    strategy: 'native',
    mapper: mapLayoutGrid,
  },
  {
    id: 'layout-benefit-cols',
    classPattern: 'benefit-cols',
    strategy: 'native',
    mapper: mapLayoutGrid,
  },
  {
    id: 'layout-next-cols',
    classPattern: 'next-cols',
    strategy: 'native',
    mapper: mapLayoutGrid,
  },
  {
    id: 'calculator',
    classPattern: 'calc',
    strategy: 'hybrid',
    mapper: mapLayoutGrid,
  },
  {
    id: 'findings-recs',
    classPattern: 'findings-recs',
    strategy: 'hybrid',
    mapper: mapLayoutGrid,
  },
  {
    id: 'takeaway',
    classPattern: 'takeaway',
    strategy: 'hybrid',
    mapper: mapTakeawayComponent,
  },
  {
    id: 'split-summary',
    classPattern: 'split-summary',
    strategy: 'hybrid',
    mapper: mapLayoutGrid,
  },
  {
    id: 'pillar-list',
    classPattern: 'pillar-list',
    strategy: 'hybrid',
    mapper: mapLayoutGrid,
  },
  {
    id: 'before-after',
    classPattern: 'before-after',
    strategy: 'hybrid',
    mapper: mapLayoutGrid,
  },
  {
    id: 'outcome-row',
    classPattern: 'outcome-row',
    strategy: 'hybrid',
    mapper: mapLayoutGrid,
  },
];

function classMatches(pattern: string | RegExp, classes: string[]): boolean {
  if (pattern instanceof RegExp) {
    return classes.some((c) => pattern.test(c));
  }
  return classes.includes(pattern);
}

/** Return the first registry entry matching a component spec (specificity: tag + class). */
export function matchComponent(spec: ComponentSpec): RegistryEntry | undefined {
  for (const entry of COMPONENT_REGISTRY) {
    if (entry.tagName && entry.tagName !== spec.tagName.toUpperCase()) continue;
    if (!classMatches(entry.classPattern, spec.classes)) continue;
    return entry;
  }
  return undefined;
}

/** Resolve mapper for a spec; returns empty result when no catalog entry matches. */
export function mapComponent(spec: ComponentSpec, shapeIdStart = 2): MapperResult {
  const entry = matchComponent(spec);
  if (!entry) return EMPTY_RESULT(shapeIdStart);
  return entry.mapper({ spec, shapeIdStart });
}

/** Strategy for a matched entry, or undefined when the spec is not in the catalog. */
export function strategyFor(spec: ComponentSpec): MapperStrategy | undefined {
  return matchComponent(spec)?.strategy;
}
