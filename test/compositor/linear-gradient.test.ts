import { describe, it, expect } from 'vitest';
import { P } from 'openxmlsdkts';
import { cssAngleToLinAng } from '../../src/coords.js';
import type { Layer } from '../../src/compositor/layer.js';
import { tryLinearGradientMapper } from '../../src/compositor/native-mappers/linear-gradient.js';
import { tryRoundedRectMapper } from '../../src/compositor/native-mappers/rounded-rect.js';
import { parseLinearGradient } from '../../src/compositor/native-mappers/css-utils.js';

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
