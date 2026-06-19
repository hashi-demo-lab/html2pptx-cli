import { describe, it, expect } from 'vitest';
import {
  advanceCorrectionPx,
  appendTextRuns,
  formatTextRunContent,
  isExportableRun,
  isMultilineRun,
  parseCssColor,
  textRunToOptions,
  verticalCorrectionPx,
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

  it('wraps multi-line paragraph runs so they reflow inside their column', () => {
    // A 3-line bullet (h ≈ 4.5× font size) must wrap, else PowerPoint's default
    // wrap="none" renders it on one line that bleeds across the column.
    const bullet = textRunToOptions({
      t: 'A new module queues behind the platform team...',
      x: 82, y: 210, w: 532, h: 63, size: 14, weight: '400',
      color: 'rgb(82,82,82)', align: 'left', transform: 'none', tag: 'li',
    });
    expect(bullet.wrap).toBe(true);
  });

  it('leaves single-line runs unwrapped (wrap="none" preserved)', () => {
    const heading = textRunToOptions({
      t: 'Manual authoring',
      x: 141, y: 173, w: 132, h: 19, size: 16, weight: '600',
      color: 'rgb(22,22,22)', align: 'left', transform: 'none', tag: 'h3',
    });
    expect(heading.wrap).toBe(false);
  });

  it('emits align=center for a browser-centered run the CSS reports as left', () => {
    // A flex-centered label: CSS text-align is left, but the ink (inkX..inkX+inkW)
    // sits centered inside the wide box [x,w] with clear slack → effectiveAlign center.
    const opts = textRunToOptions({
      t: '4.2',
      x: 100, y: 50, w: 80, h: 20, size: 14, weight: '600',
      color: 'rgb(22,22,22)', align: 'left', transform: 'none', tag: 'output',
      inkX: 130, inkW: 20, effectiveAlign: 'center',
    });
    expect(opts.align).toBe('center');
  });

  it('emits align=right for a right-hugging numeric run the CSS reports as left', () => {
    // A score column digit the browser right-aligns: ink hugs the box's right edge.
    const opts = textRunToOptions({
      t: '92%',
      x: 100, y: 50, w: 80, h: 20, size: 14, weight: '400',
      color: 'rgb(22,22,22)', align: 'left', transform: 'none', tag: 'td',
      inkX: 155, inkW: 25, effectiveAlign: 'right',
    });
    expect(opts.align).toBe('right');
  });

  it('leaves a genuinely left-aligned run untouched (no ink override)', () => {
    const opts = textRunToOptions({
      t: 'Body copy that fills its box',
      x: 64, y: 200, w: 300, h: 20, size: 14, weight: '400',
      color: 'rgb(22,22,22)', align: 'left', transform: 'none', tag: 'p',
      inkX: 64, inkW: 298, effectiveAlign: 'left',
    });
    expect(opts.align).toBe('left');
  });

  it('does not relabel a run whose effective and emitted alignment already agree', () => {
    // effectiveAlign center but CSS already center → keep the original align value.
    const opts = textRunToOptions({
      t: 'Centered title',
      x: 0, y: 0, w: 200, h: 20, size: 16, weight: '600',
      color: 'rgb(22,22,22)', align: 'center', transform: 'none', tag: 'h1',
      inkX: 50, inkW: 100, effectiveAlign: 'center',
    });
    expect(opts.align).toBe('center');
  });
});

describe('advanceCorrectionPx', () => {
  const bodyRun: TextRun = {
    t: 'A new module queues behind the platform team, then moves through design,',
    x: 82, y: 210, w: 495, h: 18, size: 14, weight: '400',
    color: 'rgb(82,82,82)', align: 'left', transform: 'none', tag: 'li',
  };

  it('adds a small positive tracking proportional to the run average advance', () => {
    const correction = advanceCorrectionPx(bodyRun);
    // A sub-pixel fraction of the average glyph advance (run.w / glyphs): strictly
    // positive so a single line stretches back toward its measured width, but well
    // under a pixel so it never visibly over-tracks. Scales with the advance —
    // doubling the average advance doubles the correction.
    const avgAdvance = bodyRun.w / bodyRun.t.length;
    const doubled = advanceCorrectionPx({ ...bodyRun, w: bodyRun.w * 2, h: 18 });
    expect(correction).toBeGreaterThan(0);
    expect(correction).toBeLessThan(0.05);
    expect(correction / avgAdvance).toBeLessThan(0.01); // sub-1% tracking ratio
    expect(doubled).toBeCloseTo(correction * 2, 6);
  });

  it('feeds into textRunToOptions on top of any CSS letter-spacing', () => {
    const opts = textRunToOptions({ ...bodyRun, letterSpacing: '0.16px' });
    expect(opts.letterSpacingPx).toBeCloseTo(0.16 + advanceCorrectionPx(bodyRun), 6);
  });

  it('skips headings above the body-text size band (they render wide, not narrow)', () => {
    expect(advanceCorrectionPx({ ...bodyRun, size: 24, w: 400, h: 28 })).toBe(0);
  });

  it('skips wrapped multi-line runs and single-glyph runs', () => {
    expect(advanceCorrectionPx({ ...bodyRun, h: 63 })).toBe(0);
    expect(advanceCorrectionPx({ ...bodyRun, t: 'x', w: 8 })).toBe(0);
  });
});

describe('verticalCorrectionPx', () => {
  const bodyRun: TextRun = {
    t: 'A new module queues behind the platform team, then moves through design,',
    x: 82, y: 210, w: 495, h: 18, size: 14, weight: '400',
    color: 'rgb(82,82,82)', align: 'left', transform: 'none', tag: 'li',
  };

  it('lifts a small single-line body run up by a sub-pixel amount scaled to size', () => {
    const lift = verticalCorrectionPx(bodyRun);
    // Positive (= shift the box UP), sub-pixel at the 14px body band, and
    // proportional to font size — a 12px line lifts less than a 14px line.
    expect(lift).toBeGreaterThan(0);
    expect(lift).toBeLessThan(1);
    expect(verticalCorrectionPx({ ...bodyRun, size: 12, h: 16 })).toBeLessThan(lift);
  });

  it('moves the emitted box up by the correction (smaller y) via appendTextRuns', () => {
    const calls: Array<{ y: number }> = [];
    const builder = {
      appendTextBox: (bounds: { y: number }) => calls.push({ y: bounds.y }),
    } as unknown as SpTreeBuilder;
    appendTextRuns(builder, { runs: [bodyRun] } as MeasureResult);
    // run.y is 210; the box y in EMU must correspond to a px value < 210 (lifted).
    const expectedPxY = bodyRun.y - verticalCorrectionPx(bodyRun);
    expect(calls).toHaveLength(1);
    // EMU is monotonic in px, so a lifted box has a strictly smaller y than the raw run.
    expect(calls[0].y).toBeLessThan(Math.round((bodyRun.y / 720) * 6_858_000));
    expect(expectedPxY).toBeLessThan(bodyRun.y);
  });

  it('skips headings above the body band, wrapped runs, and zero/negative sizes', () => {
    expect(verticalCorrectionPx({ ...bodyRun, size: 16, h: 20 })).toBe(0);
    expect(verticalCorrectionPx({ ...bodyRun, size: 32, h: 40 })).toBe(0);
    expect(verticalCorrectionPx({ ...bodyRun, h: 63 })).toBe(0); // multi-line
    expect(verticalCorrectionPx({ ...bodyRun, size: 0 })).toBe(0);
  });
});

describe('isMultilineRun', () => {
  const baseRun: TextRun = {
    t: 'x', x: 0, y: 0, w: 100, h: 20, size: 14, weight: '400',
    color: 'rgb(0,0,0)', align: 'left', transform: 'none', tag: 'li',
  };

  it('flags runs whose box is at least 2× the font size', () => {
    expect(isMultilineRun({ ...baseRun, size: 14, h: 28 })).toBe(true);
    expect(isMultilineRun({ ...baseRun, size: 14, h: 63 })).toBe(true);
  });

  it('does not flag single-line runs shorter than 2× the font size', () => {
    expect(isMultilineRun({ ...baseRun, size: 16, h: 19 })).toBe(false);
    expect(isMultilineRun({ ...baseRun, size: 10, h: 18 })).toBe(false);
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
