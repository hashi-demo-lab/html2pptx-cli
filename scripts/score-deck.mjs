#!/usr/bin/env node
// Deck quality scorer — implements docs/quality-rubric.md.
//
// Usage:
//   node scripts/score-deck.mjs <report.json> [convert-artifacts-dir] [options]
//
// Options:
//   --pptx <path>            PPTX to validate for G1 / text-extract (default: report.json `pptx`)
//   --convert-seconds <n>    Convert wall-clock for D6 (else read convert-artifacts/convert-timing.json)
//   --manual <file>          JSON overrides for human-judged dims: { D2, D3, D5, G2, G3, G4 }
//   --json                   Emit machine-readable JSON instead of the text scorecard
//   --baseline <file>        Prior scorecard JSON to diff per-slide D1 bands against (regression guard)
//
// Fully automated:  D1 (35), D4 (10), D6 (4), gate G1, pass_rate@1%, worst-5, per-slide D1 bands.
// Auto proxies:     G2/G3 from the native-text inventory (flagged for manual confirm when tripped).
// Human-judged:     D2 (25), D3 (20), D5 (6), gate G4 — carried from the --manual override file.

import fs from 'node:fs';
import path from 'node:path';
import { execFileSync } from 'node:child_process';

// ---------- args ----------
const argv = process.argv.slice(2);
const positional = [];
const opts = { json: false };
for (let i = 0; i < argv.length; i += 1) {
  const a = argv[i];
  if (a === '--json') opts.json = true;
  else if (a === '--pptx') opts.pptx = argv[++i];
  else if (a === '--convert-seconds') opts.convertSeconds = Number(argv[++i]);
  else if (a === '--manual') opts.manual = argv[++i];
  else if (a === '--baseline') opts.baseline = argv[++i];
  else positional.push(a);
}
const reportPath = positional[0];
const convertDir = positional[1];
if (!reportPath) {
  console.error('Usage: node scripts/score-deck.mjs <report.json> [convert-artifacts-dir] [--pptx p] [--convert-seconds n] [--manual f] [--baseline f] [--json]');
  process.exit(2);
}

const readJson = (p) => JSON.parse(fs.readFileSync(p, 'utf8'));
const exists = (p) => { try { fs.accessSync(p); return true; } catch { return false; } };

const report = readJson(reportPath);
const slides = report.slides ?? [];
const N = slides.length;

// ---------- D1: visual fidelity ----------
// Widened ladder (2026-06-19): 11 bands (0-10 pts) instead of 6, so the 0-4%
// range where the whole deck lives has fine resolution — a slide improving
// 3.9%->2.1% now climbs several bands instead of scoring an identical 1/5. Steps
// are 0.25% up to 1% and 0.5% from 1-4%, keeping "Broken" at >4% so that label's
// meaning (and the regression guard's sensitivity to it) is unchanged. The
// per-slide band is also the regression-guard unit, so finer bands = a tighter
// guard that catches sub-band regressions the old wide bands hid.
const D1_BAND_MAX = 10;
function d1Band(ratio) {
  if (ratio <= 0.0025) return { pts: 10, label: 'Excellent' };
  if (ratio <= 0.005) return { pts: 9, label: 'Pass' };
  if (ratio <= 0.0075) return { pts: 8, label: 'Strong' };
  if (ratio <= 0.01) return { pts: 7, label: 'Near' };
  if (ratio <= 0.015) return { pts: 6, label: 'Close' };
  if (ratio <= 0.02) return { pts: 5, label: 'Drift' };
  if (ratio <= 0.025) return { pts: 4, label: 'Fair' };
  if (ratio <= 0.03) return { pts: 3, label: 'Rough' };
  if (ratio <= 0.035) return { pts: 2, label: 'Poor' };
  if (ratio <= 0.04) return { pts: 1, label: 'Weak' };
  return { pts: 0, label: 'Broken' };
}
const PASS_RATIO = 0.005; // pass_rate@0.5%
// Continuous per-slide fidelity points (0-10), piecewise-linear through the band
// cutoffs, so the D1 SCORE moves with ANY diff change — not only when a slide
// crosses a band boundary — giving the loop fine-grained signal. The discrete
// band (d1Band, above) still drives the per-slide label + the regression guard
// ("no band dropped"); this continuous value drives the D1 number.
const D1_KNOTS = [
  [0, 10], [0.0025, 10], [0.005, 9], [0.0075, 8], [0.01, 7], [0.015, 6],
  [0.02, 5], [0.025, 4], [0.03, 3], [0.035, 2], [0.04, 1], [0.07, 0],
];
function d1Points(ratio) {
  if (ratio <= 0) return 10;
  for (let i = 1; i < D1_KNOTS.length; i += 1) {
    const [r0, p0] = D1_KNOTS[i - 1];
    const [r1, p1] = D1_KNOTS[i];
    if (ratio <= r1) return p0 + ((p1 - p0) * (ratio - r0)) / (r1 - r0);
  }
  return 0;
}
const perSlide = slides.map((s) => {
  const ratio = s.diffPixelRatio ?? (s.diffPixels / s.totalPixels);
  const band = d1Band(ratio);
  return { index: s.index, name: s.name, ratio, bandPts: band.pts, bandLabel: band.label, pts: round4(d1Points(ratio)) };
});
const d1PtsSum = perSlide.reduce((a, s) => a + s.pts, 0);
const d1BandSum = perSlide.reduce((a, s) => a + s.bandPts, 0);
const D1 = N ? (d1PtsSum / (D1_BAND_MAX * N)) * 35 : 0;
// Continuous fine-grained gradient: total diff ratio across slides. Rewards
// sub-band fidelity gains the coarse D1 bands miss (the accept tiebreaker).
const sumRatio = perSlide.reduce((a, s) => a + s.ratio, 0);
const passAt1 = perSlide.filter((s) => s.ratio <= PASS_RATIO).length;
const worst5 = [...perSlide].sort((a, b) => b.ratio - a.ratio).slice(0, 5);

// ---------- D4: native-first ratio ----------
let D4 = null;
let d4Native = 0;
let d4Raster = 0;
const layerLogPath = convertDir ? path.join(convertDir, 'layer-decisions.json') : null;
if (layerLogPath && exists(layerLogPath)) {
  const log = readJson(layerLogPath);
  for (const slide of log) {
    for (const d of slide.decisions ?? []) {
      if (d.outcome === 'native') d4Native += 1;
      else if (d.outcome === 'raster') d4Raster += 1;
    }
  }
  const denom = d4Native + d4Raster;
  D4 = denom ? (d4Native / denom) * 10 : 0;
}

// ---------- text-fidelity (Check A centering, Check B text-over-diagram) ----------
// Deterministic, area-independent checks emitted by the convert pipeline under
// --keep. Informational for now (reported, not a hard gate), but the counts +
// offending slides go into the JSON so the loop can regression-check them.
let textFidelity = null;
const fidelityPath = convertDir ? path.join(convertDir, 'text-fidelity.json') : null;
if (fidelityPath && exists(fidelityPath)) {
  const tf = readJson(fidelityPath);
  // Check A now measures OUR OUTPUT: centeringMismatches holds only freestanding
  // runs whose EMITTED alignment (resolveEmittedAlign) disagrees with the painted
  // ink — a true output-fidelity defect. Table-cell runs (placed by the component
  // mapper, not the freestanding path) are tracked separately and not counted in
  // the headline figure.
  const centering = tf.centeringMismatches ?? [];
  const tableCells = tf.tableCellMismatches ?? [];
  const overlaps = tf.diagramOverlaps ?? [];
  const uniq = (xs) => [...new Set(xs)].sort((a, b) => a - b);
  textFidelity = {
    centeringMismatches: centering.length,
    centeringSlides: uniq(centering.map((c) => c.slide)),
    tableCellMismatches: tableCells.length,
    tableCellSlides: uniq(tableCells.map((c) => c.slide)),
    diagramOverlaps: overlaps.length,
    diagramSlides: uniq(overlaps.map((o) => o.slide)),
  };
}

// ---------- D6: performance & footprint ----------
const pptxPath = opts.pptx ?? report.pptx;
let pptxBytes = null;
if (pptxPath && exists(pptxPath)) pptxBytes = fs.statSync(pptxPath).size;
let convertSeconds = opts.convertSeconds;
if (convertSeconds == null && convertDir) {
  const timingPath = path.join(convertDir, 'convert-timing.json');
  if (exists(timingPath)) convertSeconds = readJson(timingPath).seconds;
}
const sizePts = pptxBytes == null ? null : pptxBytes <= 6e6 ? 2 : pptxBytes <= 12e6 ? 1 : 0;
const clockPts = convertSeconds == null ? null : convertSeconds <= 90 ? 2 : convertSeconds <= 180 ? 1 : 0;
const D6 = (sizePts ?? 0) + (clockPts ?? 0);

// ---------- native-text inventory (G2/G3 proxies) ----------
let textInventory = null;
if (pptxPath && exists(pptxPath)) {
  try {
    const list = execFileSync('unzip', ['-Z1', pptxPath], { encoding: 'utf8' })
      .split('\n')
      .filter((e) => /^ppt\/slides\/slide\d+\.xml$/.test(e))
      .sort((a, b) => (parseInt(a.match(/slide(\d+)/)[1]) - parseInt(b.match(/slide(\d+)/)[1])));
    const perSlideText = list.map((entry) => {
      const xml = execFileSync('unzip', ['-p', pptxPath, entry], { encoding: 'utf8', maxBuffer: 64 * 1024 * 1024 });
      // Namespace-agnostic: text runs may serialize as <a:t> or as generated
      // prefixes like <p94:t> depending on how the slide part was created.
      const runs = [...xml.matchAll(/<\w+:t>([\s\S]*?)<\/\w+:t>/g)].map((m) =>
        m[1].replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>'));
      // duplicate detection: same non-trivial string appearing >1x within a slide
      const counts = new Map();
      for (const r of runs) {
        const k = r.trim();
        if (k.length >= 3) counts.set(k, (counts.get(k) ?? 0) + 1);
      }
      const dupes = [...counts.entries()].filter(([, c]) => c > 1).map(([s, c]) => ({ s, c }));
      const slideNum = parseInt(entry.match(/slide(\d+)/)[1]);
      return { slide: slideNum, runs: runs.length, chars: runs.join('').length, dupes };
    });
    textInventory = perSlideText;
  } catch (err) {
    textInventory = { error: String(err.message ?? err) };
  }
}

// ---------- gates ----------
// G1 — valid OOXML
let G1 = 'UNKNOWN';
let g1Msg = '';
if (pptxPath && exists(pptxPath)) {
  try {
    const { validateFile } = await import('@xarsh/ooxml-validator');
    const res = await validateFile(pptxPath);
    G1 = res.ok ? 'PASS' : 'FAIL';
    if (!res.ok) g1Msg = JSON.stringify(res).slice(0, 300);
  } catch (err) {
    G1 = 'UNKNOWN';
    g1Msg = String(err.message ?? err);
  }
}

// G2/G3 auto-proxies from the inventory
let g2Auto = 'UNKNOWN';
let g3Auto = 'UNKNOWN';
const g2Flags = [];
const g3Flags = [];
if (Array.isArray(textInventory)) {
  for (const t of textInventory) {
    if (t.runs === 0) g2Flags.push(t.slide);
    if (t.dupes.length) g3Flags.push({ slide: t.slide, dupes: t.dupes });
  }
  g2Auto = g2Flags.length ? 'CHECK' : 'PASS';
  g3Auto = g3Flags.length ? 'CHECK' : 'PASS';
}

// ---------- manual overrides (human-judged dims + gates) ----------
const manual = { D2: 9, D3: 8, D5: 3, G2: null, G3: null, G4: 'PASS' };
if (opts.manual && exists(opts.manual)) Object.assign(manual, readJson(opts.manual));
const G2 = manual.G2 ?? (g2Auto === 'PASS' ? 'PASS' : 'CHECK');
const G3 = manual.G3 ?? (g3Auto === 'PASS' ? 'PASS' : 'CHECK');
const G4 = manual.G4 ?? 'PASS';
const D2 = manual.D2;
const D3 = manual.D3;
const D5 = manual.D5;

// ---------- aggregate ----------
const autoScore = D1 + (D4 ?? 0) + D6;            // fully-automated subtotal (max 49)
const score = D1 + D2 + D3 + (D4 ?? 0) + D5 + D6; // full rubric (manual dims from override)
const gatesPass = G1 === 'PASS' && G2 === 'PASS' && G3 === 'PASS' && G4 === 'PASS';

// ---------- regression guard vs baseline ----------
let regressions = null;
let ratioDelta = null;
if (opts.baseline && exists(opts.baseline)) {
  const base = readJson(opts.baseline);
  const baseBy = new Map((base.perSlide ?? []).map((s) => [s.index, s.bandPts]));
  regressions = perSlide
    .filter((s) => baseBy.has(s.index) && s.bandPts < baseBy.get(s.index))
    .map((s) => ({ index: s.index, name: s.name, was: baseBy.get(s.index), now: s.bandPts }));
  const baseRatioBy = new Map((base.perSlide ?? []).map((s) => [s.index, s.ratio]));
  const baseSum = (base.perSlide ?? []).reduce((a, s) => a + s.ratio, 0);
  let improved = 0;
  let worsened = 0;
  for (const s of perSlide) {
    const b = baseRatioBy.get(s.index);
    if (b == null) continue;
    if (s.ratio < b - 1e-5) improved += 1;
    else if (s.ratio > b + 1e-5) worsened += 1;
  }
  ratioDelta = { baseSum: round(baseSum), curSum: round(sumRatio), delta: round4(sumRatio - baseSum), improved, worsened };
}

const out = {
  pptx: pptxPath,
  gates: { G1, G2, G3, G4, gatesPass, g1Msg, g2Auto, g3Auto, g2Flags, g3Flags },
  dims: {
    D1: round(D1), D2, D3, D4: D4 == null ? null : round(D4), D5, D6,
    autoScore: round(autoScore), score: round(score),
  },
  d1: { passAt1, N, bandSum: d1BandSum, worst5, sumRatio: round4(sumRatio) },
  ratioDelta,
  d4: D4 == null ? { note: 'layer-decisions.json missing' } : { native: d4Native, raster: d4Raster, ratio: round(d4Native / (d4Native + d4Raster)) },
  d6: { pptxBytes, sizePts, convertSeconds: convertSeconds ?? null, clockPts },
  perSlide,
  textInventory,
  textFidelity,
  regressions,
};

function round(x) { return Math.round(x * 100) / 100; }
function round4(x) { return Math.round(x * 10000) / 10000; }

if (opts.json) {
  console.log(JSON.stringify(out, null, 2));
  process.exit(0);
}

// ---------- text scorecard ----------
const pct = (r) => `${(r * 100).toFixed(2)}%`;
const ship = gatesPass ? 'SHIPPABLE' : 'NOT SHIPPABLE';
const L = [];
L.push(`Deck Quality — ${pptxPath ?? '(no pptx)'}`);
L.push(`  Gates:    G1 ${G1} · G2 ${G2} · G3 ${G3} · G4 ${G4}   → ${ship}`);
const d4s = D4 == null ? 'D4 --/10' : `D4 ${round(D4)}/10`;
L.push(`  Score:    D1 ${round(D1)}/35 · D2 ${D2}/25 · D3 ${D3}/20 · ${d4s} · D5 ${D5}/6 · D6 ${D6}/4 = ${round(score)}/100`);
L.push(`  Auto:     D1+D4+D6 = ${round(autoScore)}/49   (fully-automated subtotal — drives the regression guard)`);
L.push(`  pass_rate@0.5%: ${passAt1}/${N}`);
L.push(`  Σ diff-ratio: ${pct(sumRatio)} (fine gradient — accept tiebreaker; lower is better)`);
if (ratioDelta) {
  const arrow = ratioDelta.delta < 0 ? '▼' : ratioDelta.delta > 0 ? '▲' : '=';
  L.push(`  Σ vs baseline: ${pct(ratioDelta.baseSum)} → ${pct(ratioDelta.curSum)}  ${arrow}${pct(Math.abs(ratioDelta.delta))}  (${ratioDelta.improved} improved · ${ratioDelta.worsened} worsened)`);
}
L.push(`  Worst 5: ${worst5.map((s) => `${s.index} (${pct(s.ratio)})`).join(' · ')}`);
if (D4 != null) L.push(`  D4 native-first: ${d4Native}/${d4Native + d4Raster} layers native (${pct(d4Native / (d4Native + d4Raster))})`);
if (pptxBytes != null) L.push(`  D6 footprint: ${(pptxBytes / 1e6).toFixed(2)} MB${convertSeconds != null ? `, ${convertSeconds}s convert` : ''}`);
if (textFidelity) {
  L.push(textFidelity.centeringMismatches
    ? `  Text-centering: ${textFidelity.centeringMismatches} mis-aligned (slides ${textFidelity.centeringSlides.join(', ')})`
    : '  ✓ Text-centering: clean');
  if (textFidelity.tableCellMismatches) {
    L.push(`  Text-centering (table cells, informational): ${textFidelity.tableCellMismatches} (slides ${textFidelity.tableCellSlides.join(', ')})`);
  }
  L.push(textFidelity.diagramOverlaps
    ? `  Text-over-diagram: ${textFidelity.diagramOverlaps} overlap(s) (slides ${textFidelity.diagramSlides.join(', ')})`
    : '  ✓ Text-over-diagram: clean');
}
if (g2Flags.length) L.push(`  G2 CHECK — slides with 0 native runs: ${g2Flags.join(', ')}`);
if (g3Flags.length) L.push(`  G3 CHECK — duplicate runs on slides: ${g3Flags.map((f) => f.slide).join(', ')}`);
if (G1 === 'FAIL' || G1 === 'UNKNOWN') L.push(`  G1 ${G1}: ${g1Msg}`);
if (regressions && regressions.length) {
  L.push('');
  L.push(`  ⚠ D1 BAND REGRESSIONS vs baseline: ${regressions.map((r) => `slide ${r.index} ${r.was}→${r.now}`).join(' · ')}`);
}
L.push('');
L.push('  Per-slide D1 bands:');
for (const s of perSlide) {
  L.push(`    ${String(s.index).padStart(2)} ${pct(s.ratio).padStart(7)}  band ${s.bandPts} (${s.bandLabel})  ${s.name}`);
}
console.log(L.join('\n'));
