import { describe, it, expect } from 'vitest';
import {
  COMPONENT_REGISTRY,
  mapComponent,
  matchComponent,
  strategyFor,
} from '../../src/compositor/component-registry.js';
import { mapSvgComponent, svgTextExclusionSelectors } from '../../src/compositor/native-mappers/svg.js';

describe('svg mapper', () => {
  it('requests raster capture for radar SVG with text exclusions', () => {
    const result = mapSvgComponent({
      spec: {
        id: 'radar-svg',
        rootSelector: '.radar-wrap svg.radar',
        bounds: { x: 200, y: 120, w: 372, h: 300 },
        classes: ['radar'],
        tagName: 'SVG',
        dataName: 'Maturity radar',
      },
      shapeIdStart: 3,
    });

    expect(result.shapes).toHaveLength(0);
    expect(result.rasterizeSubtree).toBe(true);
    expect(result.textExclusions).toEqual([
      '.radar-wrap svg.radar text',
      '.radar-wrap svg.radar .radar-label',
    ]);
    expect(result.nextShapeId).toBe(3);
  });

  it('rasterizes tile icons without text exclusions', () => {
    const result = mapSvgComponent({
      spec: {
        id: 'inline-svg',
        rootSelector: '.tile-ic svg',
        bounds: { x: 88, y: 200, w: 26, h: 26 },
        classes: ['tile-ic'],
        tagName: 'DIV',
      },
      shapeIdStart: 4,
    });

    expect(result.rasterizeSubtree).toBe(true);
    expect(result.textExclusions).toEqual([]);
  });

  it('svgTextExclusionSelectors covers axis labels', () => {
    expect(svgTextExclusionSelectors('svg.radar')).toContain('svg.radar text');
  });
});

describe('component registry', () => {
  it('maps catalog class patterns to strategies', () => {
    const radar = matchComponent({
      id: 'radar',
      rootSelector: 'svg.radar',
      bounds: { x: 0, y: 0, w: 100, h: 100 },
      classes: ['radar'],
      tagName: 'SVG',
    });
    expect(radar?.id).toBe('radar-svg');
    expect(radar?.strategy).toBe('hybrid');

    const table = matchComponent({
      id: 'table',
      rootSelector: 'table.data-table',
      bounds: { x: 0, y: 0, w: 800, h: 300 },
      classes: ['data-table', 'compact'],
      tagName: 'TABLE',
    });
    expect(table?.id).toBe('data-table');
    expect(strategyFor({
      id: 'table',
      rootSelector: 'table.data-table',
      bounds: { x: 0, y: 0, w: 800, h: 300 },
      classes: ['data-table'],
      tagName: 'TABLE',
    })).toBe('hybrid');

    const tag = matchComponent({
      id: 'tag',
      rootSelector: 'span.tag',
      bounds: { x: 10, y: 10, w: 60, h: 18 },
      classes: ['tag', 'tag-security'],
      tagName: 'SPAN',
    });
    expect(tag?.id).toBe('tag-pill');
    expect(tag?.strategy).toBe('native');

    const calc = matchComponent({
      id: 'calc',
      rootSelector: '.calc',
      bounds: { x: 64, y: 140, w: 1152, h: 400 },
      classes: ['calc'],
      tagName: 'DIV',
    });
    expect(calc?.id).toBe('calculator');
    expect(calc?.strategy).toBe('hybrid');
  });

  it('mapComponent dispatches to the matched mapper', () => {
    const result = mapComponent({
      id: 'tag',
      rootSelector: '.tag.tag-quality',
      bounds: { x: 500, y: 300, w: 72, h: 20 },
      classes: ['tag', 'tag-quality'],
      tagName: 'SPAN',
    });
    expect(result.shapes).toHaveLength(1);
    expect(result.nextShapeId).toBe(3);
  });

  it('covers all sample deck catalog component families', () => {
    const ids = new Set(COMPONENT_REGISTRY.map((e) => e.id));
    for (const expected of [
      'data-table',
      'matrix-table',
      'radar-svg',
      'inline-svg',
      'timeline',
      'tag-pill',
      'layout-quad',
      'layout-guard-grid',
      'layout-score-row',
      'layout-gap-map',
      'layout-process-flow',
      'layout-roadmap',
      'calculator',
    ]) {
      expect(ids.has(expected), `missing registry entry: ${expected}`).toBe(true);
    }
  });
});
