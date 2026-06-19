import { describe, it, expect } from 'vitest';
import { A, P } from 'openxmlsdkts';
import { buildSliderShapes, type SliderGeom } from '../../src/compositor/native-mappers/slider.js';
import { boundsFromPx } from '../../src/pptx/sp-tree.js';

function nameOf(shape: ReturnType<typeof buildSliderShapes>[number]): string {
  return String(shape.element(P.nvSpPr)?.element(P.cNvPr)?.attribute('name')?.value ?? '');
}
function prst(shape: ReturnType<typeof buildSliderShapes>[number]): string | undefined {
  return shape.element(P.spPr)?.element(A.prstGeom)?.attribute('prst')?.value;
}
function fillHex(shape: ReturnType<typeof buildSliderShapes>[number]): string | undefined {
  return shape.element(P.spPr)?.element(A.solidFill)?.element(A.srgbClr)?.attribute('val')?.value;
}
function offset(shape: ReturnType<typeof buildSliderShapes>[number]): { x: number; cx: number } {
  const xfrm = shape.element(P.spPr)?.element(A.xfrm);
  return {
    x: Number(xfrm?.element(A.off)?.attribute('x')?.value),
    cx: Number(xfrm?.element(A.ext)?.attribute('cx')?.value),
  };
}

describe('slider mapper', () => {
  const ids = () => {
    let n = 100;
    return () => n++;
  };

  it('emits a grey track, a blue fill, and a blue circular thumb per slider', () => {
    const slider: SliderGeom = { bounds: { x: 64, y: 210, w: 516, h: 4 }, frac: 0.5 };
    const shapes = buildSliderShapes([slider], ids());

    expect(shapes).toHaveLength(3);
    const [track, fill, thumb] = shapes;

    expect(nameOf(track)).toBe('Slider track');
    expect(prst(track)).toBe('rect');
    expect(fillHex(track)).toBe('EFEFEF');

    expect(nameOf(fill)).toBe('Slider fill');
    expect(prst(fill)).toBe('rect');
    expect(fillHex(fill)).toBe('0F62FE');

    expect(nameOf(thumb)).toBe('Slider thumb');
    // Thumb is a circle (ellipse geometry) in the accent colour.
    expect(prst(thumb)).toBe('ellipse');
    expect(fillHex(thumb)).toBe('0F62FE');
  });

  it('sizes the blue fill to the value fraction and centres the thumb there', () => {
    const slider: SliderGeom = { bounds: { x: 64, y: 210, w: 516, h: 4 }, frac: 0.5 };
    const [, fill, thumb] = buildSliderShapes([slider], ids());

    // Fill starts at the rail left and runs to the thumb centre (frac * width).
    const fillStart = boundsFromPx(64, 210, 0, 0).x;
    const fillWidth = boundsFromPx(0, 0, 0.5 * 516, 0).cx;
    expect(offset(fill).x).toBe(fillStart);
    expect(offset(fill).cx).toBe(fillWidth);

    // Thumb (14px circle) is centred on the value position: x = 64 + 0.5*516 = 322.
    const thumbDiameterEmu = boundsFromPx(0, 0, 14, 0).cx;
    const thumbLeftEmu = boundsFromPx(322 - 7, 0, 0, 0).x;
    expect(offset(thumb).cx).toBe(thumbDiameterEmu);
    expect(offset(thumb).x).toBe(thumbLeftEmu);
  });

  it('insets the thumb by one radius at frac 0 so it stays inside the track', () => {
    const slider: SliderGeom = { bounds: { x: 64, y: 368, w: 516, h: 4 }, frac: 0 };
    const [, fill, thumb] = buildSliderShapes([slider], ids());

    // At frac 0 the browser keeps the thumb fully inside the rail: its centre is
    // inset by one radius (7px), so cx = 64 + 7 = 71 and a 14px fill sits under it.
    const thumbLeftEmu = boundsFromPx(71 - 7, 0, 0, 0).x; // left edge = rail start (64)
    expect(offset(thumb).x).toBe(thumbLeftEmu);
    expect(nameOf(fill)).toBe('Slider fill');
    expect(offset(fill).cx).toBe(boundsFromPx(0, 0, 7, 0).cx);
  });

  it('renders one rail/thumb set for every slider passed', () => {
    const sliders: SliderGeom[] = [
      { bounds: { x: 64, y: 210, w: 516, h: 4 }, frac: 0.1 },
      { bounds: { x: 64, y: 274, w: 516, h: 4 }, frac: 0.5 },
      { bounds: { x: 64, y: 590, w: 516, h: 4 }, frac: 0.5 },
    ];
    const shapes = buildSliderShapes(sliders, ids());
    expect(shapes.filter((s) => nameOf(s) === 'Slider thumb')).toHaveLength(3);
    expect(shapes.filter((s) => nameOf(s) === 'Slider track')).toHaveLength(3);
  });
});
