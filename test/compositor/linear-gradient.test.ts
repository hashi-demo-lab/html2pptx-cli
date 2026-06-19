import { describe, it, expect } from 'vitest';
import { P } from 'openxmlsdkts';
import { cssAngleToLinAng } from '../../src/coords.js';
import type { Layer } from '../../src/compositor/layer.js';
import { tryLinearGradientMapper } from '../../src/compositor/native-mappers/linear-gradient.js';
import { tryRoundedRectMapper } from '../../src/compositor/native-mappers/rounded-rect.js';
import { borderRadiusToCornerAdj, parseLinearGradient } from '../../src/compositor/native-mappers/css-utils.js';

function makeLayer(partial: Partial<Layer> & Pick<Layer, 'typeHint' | 'styles'>): Layer {
  return {
    id: 0,
    bounds: { x: 10, y: 20, width: 200, height: 100 },
    zIndex: 0,
    tagName: 'div',
    path: 'section > div',
    ...partial,
  };
}

describe('linear-gradient mapper', () => {
  it('parses 2-stop linear gradient with CSS angle', () => {
    const parsed = parseLinearGradient(
      'linear-gradient(180deg, rgb(255, 0, 0) 0%, rgb(0, 0, 255) 100%)',
    );
    expect(parsed).not.toBeNull();
    expect(parsed!.angleDeg).toBe(180);
    expect(parsed!.stops).toHaveLength(2);
    expect(parsed!.stops[0].pos).toBe(0);
    expect(parsed!.stops[1].pos).toBe(100_000);
  });

  it('clamps decreasing stop positions to be non-decreasing', () => {
    const parsed = parseLinearGradient(
      'linear-gradient(90deg, rgb(255, 0, 0) 60%, rgb(0, 255, 0) 20%, rgb(0, 0, 255) 80%)',
    );
    expect(parsed).not.toBeNull();
    const positions = parsed!.stops.map((s) => s.pos);
    // Input positions 60% -> 20% -> 80% must emit as monotonic non-decreasing.
    expect(positions).toEqual([60_000, 60_000, 80_000]);
    for (let i = 1; i < positions.length; i += 1) {
      expect(positions[i]).toBeGreaterThanOrEqual(positions[i - 1]);
    }
    // All positions within the OOXML 0..100000 range.
    for (const pos of positions) {
      expect(pos).toBeGreaterThanOrEqual(0);
      expect(pos).toBeLessThanOrEqual(100_000);
    }
  });

  it('builds native gradFill roundRect for a linear-gradient layer', () => {
    const layer = makeLayer({
      typeHint: 'linear-gradient',
      styles: {
        backgroundColor: 'rgba(0, 0, 0, 0)',
        backgroundImage: 'linear-gradient(180deg, rgb(255, 0, 0) 0%, rgb(0, 0, 255) 100%)',
        borderTopLeftRadius: '8px',
        borderTopRightRadius: '8px',
        borderBottomLeftRadius: '8px',
        borderBottomRightRadius: '8px',
        boxShadow: 'none',
        opacity: 1,
      },
    });

    const shape = tryLinearGradientMapper(layer, 5);
    expect(shape).not.toBeNull();
    expect(shape!.name).toBe(P.sp);

    const spPr = shape!.element(P.spPr)!;
    const grad = spPr.elements().find((e) => e.name.localName === 'gradFill');
    expect(grad).toBeDefined();

    const lin = grad!.elements().find((e) => e.name.localName === 'lin');
    expect(lin?.attribute('ang')?.value).toBe(String(cssAngleToLinAng(180)));

    const geom = spPr.elements().find((e) => e.name.localName === 'prstGeom');
    expect(geom?.attribute('prst')?.value).toBe('roundRect');
  });

  it('threads stop alpha through parseLinearGradient', () => {
    const parsed = parseLinearGradient(
      'linear-gradient(105deg, rgba(22, 22, 22, 0.92) 0%, rgba(22, 22, 22, 0.25) 100%)',
    );
    expect(parsed).not.toBeNull();
    expect(parsed!.angleDeg).toBe(105);
    expect(parsed!.stops[0].alpha).toBeCloseTo(0.92, 5);
    expect(parsed!.stops[1].alpha).toBeCloseTo(0.25, 5);
  });

  it('parses double-position stop syntax keeping the first position', () => {
    const parsed = parseLinearGradient(
      'linear-gradient(90deg, rgb(255, 255, 255) 0% 20%, transparent 20% 100%)',
    );
    expect(parsed).not.toBeNull();
    expect(parsed!.stops[0].pos).toBe(0);
    expect(parsed!.stops[1].pos).toBe(20_000);
  });

  it('returns null for solid-rect layers', () => {
    const layer = makeLayer({
      typeHint: 'solid-rect',
      styles: {
        backgroundColor: 'rgb(0, 128, 255)',
        backgroundImage: 'none',
        borderTopLeftRadius: '0px',
        borderTopRightRadius: '0px',
        borderBottomLeftRadius: '0px',
        borderBottomRightRadius: '0px',
        boxShadow: 'none',
        opacity: 1,
      },
    });
    expect(tryLinearGradientMapper(layer, 2)).toBeNull();
    expect(tryRoundedRectMapper(layer, 2)).not.toBeNull();
  });
});

describe('borderRadiusToCornerAdj', () => {
  it('maps the CSS radius to adj = radius/min(w,h) * 100000', () => {
    // 16px radius on a 100px-tall card → 16% of the short side.
    expect(borderRadiusToCornerAdj(16, 200, 100)).toBe(16_000);
    // 12px on a 120px short side → 10%.
    expect(borderRadiusToCornerAdj(12, 300, 120)).toBe(10_000);
  });

  it('caps a full pill (radius ≥ half the short side) at 50000', () => {
    expect(borderRadiusToCornerAdj(50, 100, 100)).toBe(50_000);
    expect(borderRadiusToCornerAdj(200, 100, 100)).toBe(50_000);
  });

  it('returns 0 for a zero radius or degenerate box', () => {
    expect(borderRadiusToCornerAdj(0, 100, 100)).toBe(0);
    expect(borderRadiusToCornerAdj(10, 0, 100)).toBe(0);
  });
});
