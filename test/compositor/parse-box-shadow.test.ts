import { describe, it, expect } from 'vitest';
import { parseBoxShadow, parseRingShadow } from '../../src/compositor/native-mappers/css-utils.js';

describe('parseBoxShadow', () => {
  it('returns null for none / empty', () => {
    expect(parseBoxShadow('none')).toBeNull();
    expect(parseBoxShadow('')).toBeNull();
  });

  it('ignores inset shadows', () => {
    expect(parseBoxShadow('inset 0 2px 6px rgba(0,0,0,.3)')).toBeNull();
  });

  it('parses a single rgba() shadow without shredding the color on internal commas', () => {
    const shadow = parseBoxShadow('0 2px 6px rgba(0,0,0,.3)');
    expect(shadow).not.toBeNull();
    expect(shadow!.offsetX).toBe(0);
    expect(shadow!.offsetY).toBe(2);
    expect(shadow!.blur).toBe(6);
    expect(shadow!.spread).toBe(0);
    expect(shadow!.color).toEqual({ r: 0, g: 0, b: 0, alpha: 0.3 });
  });

  it('parses an rgba() shadow with offset, blur and spread', () => {
    const shadow = parseBoxShadow('0px 2px 10px -4px rgba(16,24,40,.12)');
    expect(shadow).not.toBeNull();
    expect(shadow!.offsetX).toBe(0);
    expect(shadow!.offsetY).toBe(2);
    expect(shadow!.blur).toBe(10);
    expect(shadow!.spread).toBe(-4);
    expect(shadow!.color).toEqual({ r: 16, g: 24, b: 40, alpha: 0.12 });
  });

  it('parses an hsla() shadow whose color contains commas', () => {
    const shadow = parseBoxShadow('0 4px 8px hsla(210, 50%, 40%, 0.25)');
    expect(shadow).not.toBeNull();
    expect(shadow!.offsetY).toBe(4);
    expect(shadow!.blur).toBe(8);
    expect(shadow!.color.alpha).toBeCloseTo(0.25, 5);
  });

  it('splits a multi-layer shadow on top-level commas and skips degenerate ring layers', () => {
    // The first layer is a 0 0 0 1px hairline ring; the visible drop shadow is
    // the second layer. Top-level splitting must keep each rgba() intact.
    const shadow = parseBoxShadow(
      '0 0 0 1px rgba(22,22,22,.05), 0 2px 10px -4px rgba(16,24,40,.12)',
    );
    expect(shadow).not.toBeNull();
    expect(shadow!.offsetY).toBe(2);
    expect(shadow!.blur).toBe(10);
    expect(shadow!.spread).toBe(-4);
    expect(shadow!.color).toEqual({ r: 16, g: 24, b: 40, alpha: 0.12 });
  });

  it('handles the three-layer --elev token, returning the first visible drop shadow', () => {
    const shadow = parseBoxShadow(
      '0 0 0 1px rgba(22,22,22,.05), 0 2px 6px -2px rgba(16,24,40,.08), 0 16px 28px -16px rgba(16,24,40,.20)',
    );
    expect(shadow).not.toBeNull();
    // First non-degenerate layer (offsetY 2, blur 6), not the 0 0 0 1px ring.
    expect(shadow!.offsetY).toBe(2);
    expect(shadow!.blur).toBe(6);
    expect(shadow!.color).toEqual({ r: 16, g: 24, b: 40, alpha: 0.08 });
  });

  it('falls back to the first valid layer when every layer is degenerate', () => {
    const shadow = parseBoxShadow('0 0 0 1px rgba(22,22,22,.05)');
    expect(shadow).not.toBeNull();
    expect(shadow!.offsetX).toBe(0);
    expect(shadow!.offsetY).toBe(0);
    expect(shadow!.blur).toBe(0);
    expect(shadow!.spread).toBe(1);
    expect(shadow!.color).toEqual({ r: 22, g: 22, b: 22, alpha: 0.05 });
  });

  it('parses a color-first hex shadow (offsets after the color)', () => {
    const shadow = parseBoxShadow('#101828 0px 2px 8px 0px');
    expect(shadow).not.toBeNull();
    expect(shadow!.offsetX).toBe(0);
    expect(shadow!.offsetY).toBe(2);
    expect(shadow!.blur).toBe(8);
    expect(shadow!.color).toEqual({ r: 16, g: 24, b: 40, alpha: 1 });
  });
});

describe('parseRingShadow', () => {
  it('returns null for none / empty / drop-only shadows', () => {
    expect(parseRingShadow('none')).toBeNull();
    expect(parseRingShadow('')).toBeNull();
    expect(parseRingShadow('0 2px 6px rgba(0,0,0,.3)')).toBeNull();
    expect(parseRingShadow('0px 2px 10px -4px rgba(16,24,40,.12)')).toBeNull();
  });

  it('finds the hairline ring in a multi-layer elevation token', () => {
    const ring = parseRingShadow(
      '0 0 0 1px rgba(22,22,22,.05), 0 2px 6px -2px rgba(16,24,40,.08), 0 16px 28px -16px rgba(16,24,40,.20)',
    );
    expect(ring).not.toBeNull();
    expect(ring!.widthPx).toBe(1);
    expect(ring!.color).toEqual({ r: 22, g: 22, b: 22, alpha: 0.05 });
  });

  it('finds an inset ring (accent chip outline)', () => {
    const ring = parseRingShadow('inset 0 0 0 1px rgb(208, 226, 255)');
    expect(ring).not.toBeNull();
    expect(ring!.widthPx).toBe(1);
    expect(ring!.color).toEqual({ r: 208, g: 226, b: 255, alpha: 1 });
  });

  it('parses the computed-style order (color first, inset last)', () => {
    const ring = parseRingShadow('rgba(22, 22, 22, 0.05) 0px 0px 0px 1px inset');
    expect(ring).not.toBeNull();
    expect(ring!.widthPx).toBe(1);
    expect(ring!.color.alpha).toBeCloseTo(0.05, 5);
  });

  it('rejects negative-spread and blurred layers', () => {
    expect(parseRingShadow('0 0 0 -1px rgba(0,0,0,.5)')).toBeNull();
    expect(parseRingShadow('0 0 4px 1px rgba(0,0,0,.5)')).toBeNull();
  });
});
