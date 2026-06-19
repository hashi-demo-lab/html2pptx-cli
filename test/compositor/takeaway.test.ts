import { describe, it, expect } from 'vitest';
import type { XElement } from 'openxmlsdkts';
import { P } from 'openxmlsdkts';
import {
  mapComponent,
  matchComponent,
  strategyFor,
  type ComponentSpec,
} from '../../src/compositor/component-registry.js';
import { mapTakeawayComponent } from '../../src/compositor/native-mappers/takeaway.js';

function takeawaySpec(meta?: Record<string, unknown>): ComponentSpec {
  return {
    id: 'takeaway-0',
    rootSelector: '[data-html2pptx-component-id="html2pptx-component-1"]',
    bounds: { x: 64, y: 560, w: 1152, h: 54 },
    classes: ['takeaway'],
    tagName: 'DIV',
    dataName: 'Automation Workflows',
    meta,
  };
}

/** Find a descendant by local name (namespace-prefix agnostic). */
function byLocal(el: XElement, localName: string): XElement | undefined {
  return el.elements().find((e) => e.name.localName === localName);
}

const DARK_BOX = {
  fill: 'rgb(22, 22, 22)',
  radius: 12,
  boxShadow:
    'rgba(22, 22, 22, 0.05) 0px 0px 0px 1px, rgba(16, 24, 40, 0.12) 0px 2px 10px -4px',
};

describe('takeaway mapper', () => {
  it('is wired into the registry and resolves the takeaway entry', () => {
    const spec = takeawaySpec({ box: DARK_BOX });
    const entry = matchComponent(spec);
    expect(entry?.id).toBe('takeaway');
    expect(strategyFor(spec)).toBe('hybrid');
    // mapComponent dispatches through the registry to the takeaway mapper.
    const viaRegistry = mapComponent(spec, 7);
    expect(viaRegistry.shapes).toHaveLength(1);
  });

  it('emits a native solid roundRect with the computed fill and corner radius', () => {
    const result = mapTakeawayComponent({ spec: takeawaySpec({ box: DARK_BOX }), shapeIdStart: 5 });
    expect(result.shapes).toHaveLength(1);
    expect(result.nextShapeId).toBe(6);

    const shape = result.shapes[0];
    expect(shape.name).toBe(P.sp);

    const spPr = shape.element(P.spPr)!;
    const geom = spPr.elements().find((e) => e.name.localName === 'prstGeom');
    expect(geom?.attribute('prst')?.value).toBe('roundRect');

    // 12px radius over a 54px-tall box → ~11111/50000 of the min dimension.
    const adj = geom!.descendants().find((e) => e.name.localName === 'gd');
    expect(adj?.attribute('fmla')?.value).toMatch(/^val \d+$/);

    const fill = spPr.elements().find((e) => e.name.localName === 'solidFill');
    const srgb = fill?.elements().find((e) => e.name.localName === 'srgbClr');
    expect(srgb?.attribute('val')?.value).toBe('161616');
  });

  it('attaches an outer shadow for a parseable box-shadow', () => {
    const result = mapTakeawayComponent({
      spec: takeawaySpec({ box: { fill: 'rgb(22, 22, 22)', radius: 12, boxShadow: '#101828 0px 2px 8px 0px' } }),
      shapeIdStart: 2,
    });
    const spPr = result.shapes[0].element(P.spPr)!;
    const effectLst = byLocal(spPr, 'effectLst');
    expect(effectLst).toBeDefined();
    expect(byLocal(effectLst!, 'outerShdw')).toBeDefined();
  });

  it('attaches an outer shadow for a multi-layer rgba() box-shadow (elevation token)', () => {
    // parseBoxShadow now splits on top-level commas only, so rgba()/hsla()
    // colors with internal commas parse and the drop-shadow layer emits.
    const result = mapTakeawayComponent({
      spec: takeawaySpec({
        box: {
          fill: 'rgb(22, 22, 22)',
          radius: 12,
          boxShadow: '0 0 0 1px rgba(22,22,22,.05), 0 2px 10px -4px rgba(16,24,40,.12)',
        },
      }),
      shapeIdStart: 2,
    });
    const spPr = result.shapes[0].element(P.spPr)!;
    const effectLst = byLocal(spPr, 'effectLst');
    expect(effectLst).toBeDefined();
    const outerShdw = byLocal(effectLst!, 'outerShdw');
    expect(outerShdw).toBeDefined();
    // The visible drop-shadow layer (16,24,40 @ 12% alpha), not the ring layer.
    const srgb = byLocal(outerShdw!, 'srgbClr');
    expect(srgb?.attribute('val')?.value).toBe('101828');
    const alpha = byLocal(srgb!, 'alpha');
    expect(alpha?.attribute('val')?.value).toBe('12000');
  });

  it('omits the shadow when box-shadow is none', () => {
    const result = mapTakeawayComponent({
      spec: takeawaySpec({ box: { fill: 'rgb(237, 245, 255)', radius: 8, boxShadow: 'none' } }),
      shapeIdStart: 2,
    });
    expect(result.shapes).toHaveLength(1);
    const spPr = result.shapes[0].element(P.spPr)!;
    expect(byLocal(spPr, 'effectLst')).toBeUndefined();
    const srgb = byLocal(byLocal(spPr, 'solidFill')!, 'srgbClr');
    expect(srgb?.attribute('val')?.value).toBe('EDF5FF');
  });

  it('emits no shapes when the box meta is missing or transparent', () => {
    expect(mapTakeawayComponent({ spec: takeawaySpec(), shapeIdStart: 2 }).shapes).toHaveLength(0);
    const transparent = mapTakeawayComponent({
      spec: takeawaySpec({ box: { fill: 'rgba(0, 0, 0, 0)', radius: 0, boxShadow: 'none' } }),
      shapeIdStart: 2,
    });
    expect(transparent.shapes).toHaveLength(0);
    expect(transparent.nextShapeId).toBe(2);
  });
});
