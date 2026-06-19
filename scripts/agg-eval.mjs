#!/usr/bin/env node
// Aggregate parallel-eval candidate scorecards into a comparison table.
// Usage: node scripts/agg-eval.mjs <results-dir> <ref1> <ref2> ...
import fs from 'node:fs';
import path from 'node:path';

const dir = process.argv[2];
const refs = process.argv.slice(3);
const rows = [];
for (let i = 1; i <= refs.length; i += 1) {
  const ref = refs[i - 1];
  const f = path.join(dir, `${i}.json`);
  let r = null;
  try { r = JSON.parse(fs.readFileSync(f, 'utf8')); } catch { /* missing */ }
  if (!r || r.error) {
    rows.push({ ref, error: r?.error ?? 'no result' });
    continue;
  }
  const sum = r.d1?.sumRatio ?? null;
  const regr = (r.regressions ?? []).length;
  const delta = r.ratioDelta?.delta ?? null;
  rows.push({
    ref,
    score: r.dims?.score ?? null,
    sumRatio: sum,
    deltaPct: delta == null ? null : (delta * 100),
    improved: r.ratioDelta?.improved ?? null,
    worsened: r.ratioDelta?.worsened ?? null,
    bandRegr: regr,
    pass: r.d1?.passAt1 ?? null,
    worst: (r.d1?.worst5 ?? []).slice(0, 3).map((s) => `${s.index}:${(s.ratio * 100).toFixed(1)}%`).join(' '),
  });
}

const pct = (x, d = 2) => (x == null ? '—' : `${x.toFixed(d)}%`);
const num = (x) => (x == null ? '—' : String(x));
console.log('\n=== Parallel candidate evaluation ===');
console.log('ref                       score   Σratio   Δvs-base   impr/wors  bandRegr  pass  worst3');
console.log('─'.repeat(96));
for (const r of rows) {
  if (r.error) { console.log(`${r.ref.slice(0, 24).padEnd(24)}  ERROR: ${r.error}`); continue; }
  const flag = r.bandRegr > 0 ? ' ⚠REGRESSION' : (r.deltaPct != null && r.deltaPct < 0 ? ' ✓' : '');
  const sigma = r.sumRatio == null ? '—' : `${(r.sumRatio * 100).toFixed(2)}%`;
  console.log(
    `${r.ref.slice(0, 24).padEnd(24)}  ${num(r.score).padStart(5)}  ${sigma.padStart(7)}  ` +
    `${(r.deltaPct == null ? '—' : (r.deltaPct < 0 ? '▼' : '▲') + Math.abs(r.deltaPct).toFixed(2) + '%').padStart(9)}  ` +
    `${`${num(r.improved)}/${num(r.worsened)}`.padStart(9)}  ${num(r.bandRegr).padStart(7)}  ${num(r.pass).padStart(4)}  ${r.worst}${flag}`,
  );
}
console.log('');
// Recommend winners: Σratio decreased, no band regression.
const winners = rows.filter((r) => !r.error && r.bandRegr === 0 && r.deltaPct != null && r.deltaPct < -0.001);
if (winners.length) {
  console.log('ACCEPT candidates (Σ↓, no band regression):');
  for (const w of winners) console.log(`  • ${w.ref}  (Σ ${w.deltaPct.toFixed(2)}%, ${w.improved} slides improved)`);
} else {
  console.log('No candidate reduced Σ diff-ratio without a band regression.');
}
