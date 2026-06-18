import { describe, it, expect } from 'vitest';
import { appendTextRuns, parseCssColor, textRunToOptions } from '../../src/text/textbox.js';
import type { MeasureResult } from '../../src/text/measure.js';
import { SpTreeBuilder } from '../../src/pptx/sp-tree.js';

describe('appendTextRuns', () => {
  it('skips th/td runs so table text is not duplicated as freestanding textboxes', () => {
    const appended: string[] = [];
    const builder = {
      appendTextBox: (_bounds: unknown, opts: { text: string }) => {
        appended.push(opts.text);
      },
    } as unknown as SpTreeBuilder;

    const result: MeasureResult = {
      runs: [
        { t: 'Heading', x: 10, y: 10, w: 100, h: 20, size: 16, weight: '600', color: 'rgb(22,22,22)', align: 'left', transform: 'none', tag: 'h1' },
        { t: 'Cell', x: 20, y: 40, w: 80, h: 20, size: 12, weight: '400', color: 'rgb(22,22,22)', align: 'left', transform: 'none', tag: 'td' },
        { t: 'Header', x: 20, y: 20, w: 80, h: 20, size: 12, weight: '600', color: 'rgb(255,255,255)', align: 'left', transform: 'none', tag: 'th' },
      ],
    };

    appendTextRuns(builder, result);
    expect(appended).toEqual(['Heading']);
  });
});

describe('textRunToOptions', () => {
  it('maps alignment, font family, and non-rgb colors', () => {
    const opts = textRunToOptions({
      t: 'Centered',
      x: 0,
      y: 0,
      w: 100,
      h: 20,
      size: 16,
      weight: '600',
      color: '#0f62fe',
      align: 'center',
      transform: 'none',
      fontFamily: '"IBM Plex Sans", Arial, sans-serif',
      tag: 'text',
    });

    expect(opts.align).toBe('center');
    expect(opts.typeface).toBe('IBM Plex Sans');
    expect(opts.color).toEqual({ r: 15, g: 98, b: 254 });
    expect(opts.bold).toBe(true);
  });

  it('parses hsl colors', () => {
    expect(parseCssColor('hsl(210, 100%, 50%)')).toMatchObject({ r: 0, g: 128, b: 255, alpha: 1 });
  });
});
