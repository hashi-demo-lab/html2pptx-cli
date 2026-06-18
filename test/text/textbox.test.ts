import { describe, it, expect } from 'vitest';
import {
  appendTextRuns,
  formatTextRunContent,
  isExportableRun,
  parseCssColor,
  textRunToOptions,
} from '../../src/text/textbox.js';
import { MIN_TEXT_ALPHA, type MeasureResult, type TextRun } from '../../src/text/measure.js';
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

  it('emits one text box per per-line run, each at its own bounds', () => {
    const calls: Array<{ text: string; bounds: { y: number } }> = [];
    const builder = {
      appendTextBox: (bounds: { y: number }, opts: { text: string }) => {
        calls.push({ text: opts.text, bounds });
      },
    } as unknown as SpTreeBuilder;

    // Two runs from one <br>-split element: same x/size, stacked y, distinct idx.
    const result: MeasureResult = {
      runs: [
        { t: 'AI Readiness', x: 64, y: 200, w: 300, h: 53, size: 48, weight: '600', color: 'rgb(22,22,22)', align: 'left', transform: 'none', tag: 'h1', idx: 0 },
        { t: 'Assessment', x: 64, y: 253, w: 260, h: 53, size: 48, weight: '600', color: 'rgb(22,22,22)', align: 'left', transform: 'none', tag: 'h1', idx: 1 },
      ],
    };

    appendTextRuns(builder, result);
    expect(calls.map((c) => c.text)).toEqual(['AI Readiness', 'Assessment']);
    expect(calls[1].bounds.y).toBeGreaterThan(calls[0].bounds.y);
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

describe('isExportableRun', () => {
  const baseRun: TextRun = {
    t: 'x', x: 0, y: 0, w: 10, h: 10, size: 12, weight: '400',
    color: 'rgb(0,0,0)', align: 'left', transform: 'none', tag: 'text',
  };

  it('skips text below the minimum alpha threshold', () => {
    expect(isExportableRun({ ...baseRun, color: `rgba(0,0,0,${MIN_TEXT_ALPHA - 0.01})` })).toBe(false);
  });

  it('keeps text at or above the minimum alpha threshold', () => {
    expect(isExportableRun({ ...baseRun, color: `rgba(0,0,0,${MIN_TEXT_ALPHA + 0.01})` })).toBe(true);
  });

  it('keeps fully opaque text', () => {
    expect(isExportableRun(baseRun)).toBe(true);
  });
});

describe('formatTextRunContent', () => {
  const baseRun: TextRun = {
    t: 'hello', x: 0, y: 0, w: 10, h: 10, size: 12, weight: '400',
    color: 'rgb(0,0,0)', align: 'left', transform: 'none', tag: 'text',
  };

  it('uppercases text under text-transform: uppercase (R8)', () => {
    expect(formatTextRunContent({ ...baseRun, transform: 'uppercase' })).toBe('HELLO');
  });

  it('leaves text unchanged when transform is none', () => {
    expect(formatTextRunContent(baseRun)).toBe('hello');
  });
});
