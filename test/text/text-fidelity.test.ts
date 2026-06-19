import { describe, it, expect } from 'vitest';
import {
  deriveEffectiveAlign,
  normalizeEmittedAlign,
  boxOverlapFraction,
  type TextRun,
} from '../../src/text/measure.js';
import {
  findCenteringMismatches,
  findDiagramOverlaps,
  isDiagramRaster,
  TEXT_OVER_DIAGRAM_MIN_OVERLAP,
  type RasterBox,
} from '../../src/convert/pipeline.js';

// A minimal opaque-black run; tests override the fields they care about.
function run(overrides: Partial<TextRun>): TextRun {
  return {
    t: 'x',
    x: 0,
    y: 0,
    w: 10,
    h: 10,
    size: 16,
    weight: '400',
    color: 'rgb(22, 22, 22)',
    align: 'left',
    transform: 'none',
    ...overrides,
  };
}

describe('deriveEffectiveAlign (Check A classification)', () => {
  it("returns 'center' for a centered glyph in a wide box", () => {
    // 28px ring node, a ~10px digit centered: ink spans 9..19 (center 14 == box center 14).
    expect(
      deriveEffectiveAlign({ boxLeft: 100, boxWidth: 28, inkLeft: 109, inkWidth: 10 }),
    ).toBe('center');
  });

  it("returns 'left' for left-aligned text (ink fills the box)", () => {
    // Ink starts at the box's left edge and nearly fills it — no meaningful slack.
    expect(
      deriveEffectiveAlign({ boxLeft: 50, boxWidth: 120, inkLeft: 50, inkWidth: 118 }),
    ).toBe('left');
  });

  it("returns 'left' for a left-hugging glyph in a wide box (slack on the right only)", () => {
    // Wide box but the ink hugs the left edge → still left-aligned, not centered.
    expect(
      deriveEffectiveAlign({ boxLeft: 0, boxWidth: 200, inkLeft: 1, inkWidth: 30 }),
    ).toBe('left');
  });

  it("returns 'right' for a right-justified glyph in a wide box", () => {
    // Box 0..200, ink hugs the right edge: 170..200.
    expect(
      deriveEffectiveAlign({ boxLeft: 0, boxWidth: 200, inkLeft: 170, inkWidth: 30 }),
    ).toBe('right');
  });

  it('treats sub-slack width differences as left (no false centering)', () => {
    // Only 3px slack (< 4px threshold) → left even though geometrically centered.
    expect(
      deriveEffectiveAlign({ boxLeft: 0, boxWidth: 100, inkLeft: 1.5, inkWidth: 97 }),
    ).toBe('left');
  });
});

describe('normalizeEmittedAlign', () => {
  it('maps css/svg align values to {left,center,right}', () => {
    expect(normalizeEmittedAlign('center')).toBe('center');
    expect(normalizeEmittedAlign('right')).toBe('right');
    expect(normalizeEmittedAlign('end')).toBe('right');
    expect(normalizeEmittedAlign('start')).toBe('left');
    expect(normalizeEmittedAlign(undefined)).toBe('left');
  });
});

describe('boxOverlapFraction (Check B geometry)', () => {
  it('returns 1 when the text box is fully inside the layer', () => {
    const a = { x: 10, y: 10, w: 20, h: 10 };
    const b = { x: 0, y: 0, w: 100, h: 100 };
    expect(boxOverlapFraction(a, b)).toBe(1);
  });

  it('returns 0 for disjoint boxes', () => {
    const a = { x: 0, y: 0, w: 10, h: 10 };
    const b = { x: 100, y: 100, w: 10, h: 10 };
    expect(boxOverlapFraction(a, b)).toBe(0);
  });

  it('returns the covered fraction of the text box for a partial overlap', () => {
    // text 0..10 × 0..10 (area 100); layer covers x 5..15, y 0..10 → 5×10 = 50.
    const a = { x: 0, y: 0, w: 10, h: 10 };
    const b = { x: 5, y: 0, w: 100, h: 10 };
    expect(boxOverlapFraction(a, b)).toBeCloseTo(0.5, 5);
  });

  it('returns 0 for a zero-area text box', () => {
    expect(boxOverlapFraction({ x: 0, y: 0, w: 0, h: 10 }, { x: 0, y: 0, w: 10, h: 10 })).toBe(0);
  });
});

describe('findCenteringMismatches (Check A — output fidelity)', () => {
  // Check A now compares the painted ink (`effectiveAlign`) against the alignment
  // we actually EMIT, not the raw CSS `align`. For freestanding runs the emitted
  // alignment is `resolveEmittedAlign(run)`, which prefers `effectiveAlign` when it
  // is center/right — so a freestanding run the browser centers is now re-emitted
  // centered and is NOT a mismatch. Only runs we genuinely emit out of agreement
  // with the ink count.

  it('does NOT flag a freestanding run we emit centered with centered ink', () => {
    // CSS align 'left' but browser-centered ink → resolveEmittedAlign emits
    // 'center', matching the ink. This is the recent fix: such runs used to be
    // flagged (CSS align 'left' ≠ ink center); they no longer are.
    const centered = run({
      t: '3',
      x: 100,
      w: 28,
      align: 'left',
      inkX: 109,
      inkW: 10,
      effectiveAlign: 'center',
    });
    const { freestanding, tableCell } = findCenteringMismatches(18, [centered]);
    expect(freestanding).toHaveLength(0);
    expect(tableCell).toHaveLength(0);
  });

  it('flags a run we emit left while the ink is centered', () => {
    // Emitted-left over centered ink is a genuine output defect. On the
    // freestanding path resolveEmittedAlign would lift such a run to 'center'
    // (so freestanding runs cannot land here) — the case survives only for
    // table-cell runs, whose emitted alignment follows the computed CSS align
    // rather than the ink. The mismatch IS flagged (table-cell bucket).
    const cell = run({
      t: 'Score',
      tag: 'td',
      x: 0,
      w: 120,
      align: 'left',
      inkX: 55,
      inkW: 10,
      effectiveAlign: 'center',
    });
    const { freestanding, tableCell } = findCenteringMismatches(18, [cell]);
    expect(freestanding).toHaveLength(0);
    expect(tableCell).toHaveLength(1);
    expect(tableCell[0]).toMatchObject({ emittedAlign: 'left', effectiveAlign: 'center' });
  });

  it('flags a TABLE-CELL run we emit left while the ink is centered (separate bucket)', () => {
    // Table cells are placed by the component mapper, not resolveEmittedAlign, so
    // their emitted alignment follows the computed CSS align. A cell with CSS align
    // 'left' but browser-centered ink IS a real mismatch — but it is reported in
    // the table-cell bucket, not the headline freestanding count.
    const cell = run({
      t: '4.2',
      tag: 'td',
      x: 0,
      w: 80,
      align: 'left',
      inkX: 35,
      inkW: 10,
      effectiveAlign: 'center',
    });
    const { freestanding, tableCell } = findCenteringMismatches(25, [cell]);
    expect(freestanding).toHaveLength(0);
    expect(tableCell).toHaveLength(1);
    expect(tableCell[0]).toMatchObject({
      slide: 25,
      text: '4.2',
      boxW: 80,
      inkW: 10,
      emittedAlign: 'left',
      effectiveAlign: 'center',
      source: 'table-cell',
    });
  });

  it('does not flag runs whose emitted align already matches the painted align', () => {
    const ok = run({ align: 'center', inkX: 9, inkW: 10, x: 0, w: 28, effectiveAlign: 'center' });
    const { freestanding, tableCell } = findCenteringMismatches(1, [ok]);
    expect(freestanding).toHaveLength(0);
    expect(tableCell).toHaveLength(0);
  });

  it('ignores runs without ink/effectiveAlign data', () => {
    const noInk = run({ align: 'left', effectiveAlign: undefined });
    const { freestanding, tableCell } = findCenteringMismatches(1, [noInk]);
    expect(freestanding).toHaveLength(0);
    expect(tableCell).toHaveLength(0);
  });

  it('does not flag an emitted-center title whose ink fills its box (ambiguous)', () => {
    // Centered title that fills its box → effectiveAlign falls back to 'left',
    // but it renders identically under center/left, so it is not a real mismatch.
    const filled = run({ align: 'center', x: 0, w: 200, inkX: 1, inkW: 198, effectiveAlign: 'left' });
    const { freestanding, tableCell } = findCenteringMismatches(22, [filled]);
    expect(freestanding).toHaveLength(0);
    expect(tableCell).toHaveLength(0);
  });
});

describe('isDiagramRaster (Check B layer filter)', () => {
  it('treats svg/img/canvas and diagram-named elements as diagrams', () => {
    expect(isDiagramRaster('svg', 'radar')).toBe(true);
    expect(isDiagramRaster('IMG', '')).toBe(true);
    expect(isDiagramRaster('div', 'maturity-chart')).toBe(true);
    expect(isDiagramRaster('div', 'donut legend')).toBe(true);
  });

  it('does not treat card/section/background containers as diagrams', () => {
    expect(isDiagramRaster('div', 'card quad')).toBe(false);
    expect(isDiagramRaster('section', 'slide layer-band')).toBe(false);
    expect(isDiagramRaster('div', 'findings-panel')).toBe(false);
    expect(isDiagramRaster(undefined, '')).toBe(false);
  });
});

describe('findDiagramOverlaps (Check B)', () => {
  const radar: RasterBox = { layerId: 10000, box: { x: 200, y: 100, w: 400, h: 400 } };

  it('flags a native label sitting on top of a raster layer beyond the threshold', () => {
    const label = run({ t: 'Governance', x: 220, y: 120, w: 60, h: 16 });
    const found = findDiagramOverlaps(7, [label], [radar]);
    expect(found).toHaveLength(1);
    expect(found[0]).toMatchObject({ slide: 7, text: 'Governance', layerId: 10000 });
    expect(found[0].overlapPct).toBeGreaterThan(TEXT_OVER_DIAGRAM_MIN_OVERLAP * 100);
  });

  it('does not flag a label that merely touches the raster edge', () => {
    // Label x 150..210, raster x 200..600 → only 10/60 ≈ 17% overlaps (< 30%).
    const label = run({ t: 'Edge', x: 150, y: 120, w: 60, h: 16 });
    expect(findDiagramOverlaps(7, [label], [radar])).toHaveLength(0);
  });

  it('attributes a run to its single most-overlapping layer', () => {
    const other: RasterBox = { layerId: 10001, box: { x: 0, y: 0, w: 10, h: 10 } };
    const label = run({ t: 'Center', x: 300, y: 200, w: 80, h: 20 });
    const found = findDiagramOverlaps(7, [label], [other, radar]);
    expect(found).toHaveLength(1);
    expect(found[0].layerId).toBe(10000);
  });

  // Ancestry guard (the slide-7 false-positive fix). A diagram's OWN descendant
  // text (e.g. an `<svg class="radar">`'s `<text>` axis labels, whose source idx
  // is recorded in the raster's `descendantRunIdx`) sits inside the raster box by
  // design and must NOT be flagged. Genuine external text — authored outside the
  // diagram subtree, so absent from `descendantRunIdx` — must STILL be flagged.
  it('does NOT flag a diagram label that is a DOM descendant of that diagram', () => {
    // The radar's own "Automation" axis label: idx 5, fully over the radar raster,
    // but its source element is inside the radar SVG → in descendantRunIdx.
    const ownLabel = run({ t: 'Automation', x: 300, y: 200, w: 80, h: 20, idx: 5 });
    const radarWithLabels: RasterBox = { ...radar, descendantRunIdx: new Set([5]) };
    expect(findDiagramOverlaps(7, [ownLabel], [radarWithLabels])).toHaveLength(0);
  });

  it('STILL flags external text that occludes a diagram it is not a descendant of', () => {
    // A caption authored outside the radar SVG that lands over it: same geometry as
    // the own-label case, but its idx (9) is NOT in the radar's descendantRunIdx —
    // genuine occlusion, must fire.
    const external = run({ t: 'DRAFT', x: 300, y: 200, w: 80, h: 20, idx: 9 });
    const radarWithLabels: RasterBox = { ...radar, descendantRunIdx: new Set([5]) };
    const found = findDiagramOverlaps(7, [external], [radarWithLabels]);
    expect(found).toHaveLength(1);
    expect(found[0]).toMatchObject({ slide: 7, text: 'DRAFT', layerId: 10000 });
    expect(found[0].overlapPct).toBeGreaterThan(TEXT_OVER_DIAGRAM_MIN_OVERLAP * 100);
  });

  it('excludes a run only from the diagram it belongs to, not from a different one it occludes', () => {
    // A label that is a descendant of radar (idx 5) but geometrically lands over a
    // SEPARATE, unrelated diagram raster it is not part of → flagged for the other.
    const otherDiagram: RasterBox = {
      layerId: 10002,
      box: { x: 280, y: 180, w: 200, h: 200 },
      descendantRunIdx: new Set(), // the run is NOT a descendant of this one
    };
    const radarWithLabels: RasterBox = { ...radar, descendantRunIdx: new Set([5]) };
    const label = run({ t: 'Automation', x: 300, y: 200, w: 80, h: 20, idx: 5 });
    const found = findDiagramOverlaps(7, [label], [radarWithLabels, otherDiagram]);
    expect(found).toHaveLength(1);
    expect(found[0].layerId).toBe(10002);
  });
});
