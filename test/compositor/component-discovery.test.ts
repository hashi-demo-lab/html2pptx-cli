import { describe, it, expect } from 'vitest';
import { selectorsForSpecs } from '../../src/compositor/component-discovery.js';
import type { ComponentSpec } from '../../src/compositor/component-registry.js';

describe('selectorsForSpecs', () => {
  it('includes selectors only for registry-matched components', () => {
    const specs: ComponentSpec[] = [
      {
        id: 'tag-0',
        rootSelector: '.tag',
        bounds: { x: 0, y: 0, w: 40, h: 20 },
        classes: ['tag', 'tag-info'],
        tagName: 'SPAN',
      },
      {
        id: 'unknown-0',
        rootSelector: '.not-in-catalog',
        bounds: { x: 0, y: 0, w: 10, h: 10 },
        classes: ['not-in-catalog'],
        tagName: 'DIV',
      },
    ];

    expect(selectorsForSpecs(specs)).toEqual(['.tag']);
  });
});
