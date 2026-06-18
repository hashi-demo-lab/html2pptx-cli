import { describe, it, expect } from 'vitest';
import { P } from 'openxmlsdkts';
import { cssAngleToLinAng } from '../../src/coords.js';
import { buildLinearGradientRoundRect, buildSolidRoundRect } from '../../src/pptx/shapes.js';
import { boundsFromPx } from '../../src/pptx/sp-tree.js';

describe('shapes builders', () => {
  it('builds solid-fill roundRect with srgbClr', () => {
    const shape = buildSolidRoundRect(2, boundsFromPx(0, 0, 100, 50), { r: 0, g: 128, b: 255 });
    expect(shape.name).toBe(P.sp);

    const spPr = shape.element(P.spPr)!;
    const solid = spPr.elements().find((e) => e.name.localName === 'solidFill');
    expect(solid).toBeDefined();

    const srgb = solid!.elements().find((e) => e.name.localName === 'srgbClr');
    expect(srgb?.attribute('val')?.value).toBe('0080FF');

    const geom = spPr.elements().find((e) => e.name.localName === 'prstGeom');
    expect(geom?.attribute('prst')?.value).toBe('roundRect');
  });

  it('builds linear gradient with 2 stops and a:lin@ang from CSS angle', () => {
    const shape = buildLinearGradientRoundRect(
      3,
      boundsFromPx(10, 10, 200, 100),
      [
        { pos: 0, color: { r: 255, g: 0, b: 0 } },
        { pos: 100_000, color: { r: 0, g: 0, b: 255 } },
      ],
      180,
    );

    const spPr = shape.element(P.spPr)!;
    const grad = spPr.elements().find((e) => e.name.localName === 'gradFill');
    expect(grad).toBeDefined();

    const gsLst = grad!.elements().find((e) => e.name.localName === 'gsLst');
    const stops = gsLst!.elements().filter((e) => e.name.localName === 'gs');
    expect(stops).toHaveLength(2);
    expect(stops[0].attribute('pos')?.value).toBe('0');
    expect(stops[1].attribute('pos')?.value).toBe('100000');

    const lin = grad!.elements().find((e) => e.name.localName === 'lin');
    expect(lin?.attribute('ang')?.value).toBe(String(cssAngleToLinAng(180)));
    expect(lin?.attribute('scaled')?.value).toBe('1');
  });
});
