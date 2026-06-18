import { describe, expect, it } from 'vitest';
import type { Layer } from '../../src/compositor/layer.js';
import {
  DETERMINISTIC_LAYER_TYPE_HINTS,
  isDeterministicNativeLayer,
  shouldSkipLayerDiff,
} from '../../src/diff/deterministic-mappers.js';

function makeLayer(typeHint: Layer['typeHint'], boxShadow = 'none'): Layer {
  return {
    id: 1,
    bounds: { x: 0, y: 0, width: 100, height: 40 },
    zIndex: 0,
    typeHint,
    styles: {
      backgroundColor: 'rgb(255,0,0)',
      backgroundImage: 'none',
      borderTopLeftRadius: '0px',
      borderTopRightRadius: '0px',
      borderBottomLeftRadius: '0px',
      borderBottomRightRadius: '0px',
      boxShadow,
      opacity: 1,
    },
    tagName: 'DIV',
    path: 'section.card',
  };
}

describe('deterministic native mappers', () => {
  it('allowlists solid-rect and linear-gradient type hints', () => {
    expect([...DETERMINISTIC_LAYER_TYPE_HINTS]).toEqual(['solid-rect', 'linear-gradient']);
  });

  it('skips diff for solid fills without outer shadow', () => {
    expect(isDeterministicNativeLayer(makeLayer('solid-rect'))).toBe(true);
    expect(shouldSkipLayerDiff(makeLayer('solid-rect'))).toBe(true);
  });

  it('skips diff for simple linear gradients without outer shadow', () => {
    expect(isDeterministicNativeLayer(makeLayer('linear-gradient'))).toBe(true);
    expect(shouldSkipLayerDiff(makeLayer('linear-gradient'))).toBe(true);
  });

  it('still diffs shadowed deterministic layers', () => {
    const shadowed = makeLayer('solid-rect', '0 4px 8px rgba(0,0,0,0.2)');
    expect(isDeterministicNativeLayer(shadowed)).toBe(false);
    expect(shouldSkipLayerDiff(shadowed)).toBe(false);
  });

  it('does not skip complex layers', () => {
    expect(shouldSkipLayerDiff(makeLayer('complex'))).toBe(false);
  });
});
