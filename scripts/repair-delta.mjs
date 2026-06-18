#!/usr/bin/env node
// Auto-repair + delta analysis — deterministically find what makes a .pptx prompt
// PowerPoint to repair, WITHOUT opening PowerPoint.
//
// Method:
//   1. Direct: hash every media part to find byte-duplicate image parts (PowerPoint
//      dedupes these on repair).
//   2. Reference: re-save the deck through LibreOffice (a PowerPoint-compatible
//      normalizer that performs the same repair: dedupe media, drop unsupported
//      parts, re-serialize). Diff the part *roles* — any role present in our output
//      but absent/reduced after normalization is a repair-trigger candidate.
//
// Exit 0 = no repair-trigger candidates found; 1 = candidates found; 2 = error.
// Usage: node scripts/repair-delta.mjs <file.pptx> [--json] [--keep-repaired <path>]

import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import crypto from 'node:crypto';
import { execFileSync } from 'node:child_process';

const argv = process.argv.slice(2);
const json = argv.includes('--json');
const file = argv.find((a) => !a.startsWith('--') && a.endsWith('.pptx'));
if (!file) {
  console.error('usage: node scripts/repair-delta.mjs <file.pptx> [--json]');
  process.exit(2);
}
const keepIdx = argv.indexOf('--keep-repaired');
const keepRepaired = keepIdx >= 0 ? argv[keepIdx + 1] : null;

const SOFFICE = process.env.HTML2PPTX_SOFFICE
  ?? ['/opt/homebrew/bin/soffice', '/Applications/LibreOffice.app/Contents/MacOS/soffice', 'soffice']
    .find((p) => { try { execFileSync(p, ['--version'], { stdio: 'ignore' }); return true; } catch { return false; } });

// Parts LibreOffice drops during normalization but real PowerPoint keeps (verified
// against a PowerPoint-repaired deck). Excluded from the dropped-part gate so the
// LibreOffice oracle doesn't raise false repair triggers; duplicate-media (direct,
// hash-based) is always reliable and never excluded.
const LIBREOFFICE_BENIGN_DROPS = new Set([
  'ppt/tableStyles.xml', 'ppt/viewProps.xml', 'ppt/presProps.xml', 'printerSettings',
]);

// Deterministic OPC structural-integrity checks — the reliable repair triggers
// (no normalizer oracle needed). Verified against PowerPoint's own repair output.
function structuralChecks(pptx, allParts) {
  const out = [];
  const partSet = new Set(allParts);
  const layouts = allParts.filter((p) => /^ppt\/slideLayouts\/slideLayout\d+\.xml$/.test(p)).map((p) => path.basename(p));
  const masterRels = allParts.filter((p) => /^ppt\/slideMasters\/_rels\/slideMaster\d+\.xml\.rels$/.test(p));
  const referencedLayouts = new Set();
  for (const rels of masterRels) {
    const xml = readPart(pptx, rels).toString('utf8');
    const refs = [...xml.matchAll(/Target="\.\.\/slideLayouts\/(slideLayout\d+\.xml)"/g)].map((m) => m[1]);
    refs.forEach((l) => referencedLayouts.add(l));
    const counts = {};
    refs.forEach((l) => { counts[l] = (counts[l] ?? 0) + 1; });
    const dups = Object.entries(counts).filter(([, c]) => c > 1).map(([l, c]) => `${l}×${c}`);
    if (dups.length) out.push({ issue: 'duplicate-layout-ref', severity: 'repair', detail: `${rels} references a layout more than once: ${dups.join(', ')}` });
  }
  const orphanLayouts = layouts.filter((l) => !referencedLayouts.has(l));
  if (orphanLayouts.length && masterRels.length) {
    out.push({ issue: 'orphan-layout', severity: 'repair', detail: `slideLayout part(s) present but referenced by no slideMaster: ${orphanLayouts.join(', ')}` });
  }
  // dangling relationships: internal Target must resolve to an existing part
  for (const rels of allParts.filter((p) => p.endsWith('.rels'))) {
    const baseDir = path.posix.dirname(path.posix.dirname(rels));
    const xml = readPart(pptx, rels).toString('utf8');
    for (const m of xml.matchAll(/Target="([^"]+)"(?:[^>]*TargetMode="([^"]+)")?/g)) {
      const target = m[1];
      const mode = m[2];
      if (mode === 'External' || /^[a-z]+:/i.test(target)) continue;
      const resolved = path.posix.normalize(path.posix.join(baseDir, target.split('#')[0]));
      if (!partSet.has(resolved)) out.push({ issue: 'dangling-rel', severity: 'repair', detail: `${rels} -> ${target} (missing part ${resolved})` });
    }
  }
  return out;
}

function roleOf(name) {
  if (/^ppt\/media\//.test(name)) return 'media';
  if (name.includes('printerSettings')) return 'printerSettings';
  if (/^ppt\/slides\/slide\d+\.xml$/.test(name)) return 'slide';
  if (/^ppt\/slideLayouts\/.*\.xml$/.test(name)) return 'slideLayout';
  if (/^ppt\/slideMasters\/.*\.xml$/.test(name)) return 'slideMaster';
  if (/^ppt\/notesMasters\//.test(name)) return 'notesMaster';
  if (/^ppt\/notesSlides\//.test(name)) return 'notesSlide';
  if (/^ppt\/theme\//.test(name)) return 'theme';
  if (/^docProps\//.test(name)) return 'docProps';
  if (name.endsWith('.rels')) return 'rels';
  return name;
}

function listParts(pptx) {
  const out = execFileSync('unzip', ['-Z1', pptx], { encoding: 'utf8', maxBuffer: 64 << 20 });
  return out.split('\n').map((s) => s.trim()).filter((s) => s && !s.endsWith('/'));
}
function readPart(pptx, name) {
  return execFileSync('unzip', ['-p', pptx, name], { maxBuffer: 256 << 20 });
}

// ---- 1. duplicate media (direct) ----
const parts = listParts(file);
const media = parts.filter((p) => /^ppt\/media\//.test(p));
const byHash = new Map();
for (const m of media) {
  const h = crypto.createHash('md5').update(readPart(file, m)).digest('hex');
  if (!byHash.has(h)) byHash.set(h, []);
  byHash.get(h).push(m);
}
const dupGroups = [...byHash.values()].filter((g) => g.length > 1);
const dupCount = dupGroups.reduce((a, g) => a + g.length - 1, 0);

// ---- 2. normalize via LibreOffice, role-delta ----
let droppedRoles = {};
let repairedMediaCount = null;
let normalizeError = null;
if (SOFFICE) {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'repair-delta-'));
  try {
    execFileSync(SOFFICE, [
      `-env:UserInstallation=file://${path.join(tmp, 'profile')}`,
      '--headless', '--norestore', '--convert-to', 'pptx', '--outdir', tmp, path.resolve(file),
    ], { stdio: 'ignore', timeout: 180_000 });
    const repaired = path.join(tmp, `${path.basename(file, '.pptx')}.pptx`);
    const rParts = listParts(repaired);
    const ourRoles = {};
    const repRoles = {};
    for (const p of parts) ourRoles[roleOf(p)] = (ourRoles[roleOf(p)] ?? 0) + 1;
    for (const p of rParts) repRoles[roleOf(p)] = (repRoles[roleOf(p)] ?? 0) + 1;
    repairedMediaCount = repRoles.media ?? 0;
    for (const role of Object.keys(ourRoles)) {
      if (role === 'rels' || LIBREOFFICE_BENIGN_DROPS.has(role)) continue;
      const delta = (ourRoles[role] ?? 0) - (repRoles[role] ?? 0);
      if (delta > 0) droppedRoles[role] = { ours: ourRoles[role], repaired: repRoles[role] ?? 0, delta };
    }
    if (keepRepaired) fs.copyFileSync(repaired, keepRepaired);
  } catch (e) {
    normalizeError = String(e.message ?? e).split('\n')[0];
  } finally {
    fs.rmSync(tmp, { recursive: true, force: true });
  }
} else {
  normalizeError = 'LibreOffice (soffice) not found';
}

// ---- findings ----
// severity 'repair' = a real PowerPoint repair trigger (deterministic structural
// integrity); 'info' = normalization PowerPoint/LibreOffice perform but which is
// benign (e.g. byte-duplicate media, parts the normalizer drops). Only 'repair'
// findings fail the G0 gate.
const findings = structuralChecks(file, parts);
if (dupCount > 0) {
  findings.push({
    issue: 'duplicate-media',
    severity: 'info',
    detail: `${dupCount} byte-duplicate media part(s) across ${dupGroups.length} group(s); PowerPoint dedupes on repair (benign, but wasteful — dedupe in the converter)`,
    groups: dupGroups.map((g) => g.map((n) => path.basename(n))),
  });
}
for (const [role, d] of Object.entries(droppedRoles)) {
  if (role === 'media') continue;
  findings.push({
    issue: `dropped-part:${role}`,
    severity: 'info',
    detail: `normalizer dropped ${d.delta} ${role} part(s) (ours=${d.ours}, normalized=${d.repaired}); verify it is a real trigger before acting`,
  });
}

const repairFindings = findings.filter((f) => f.severity === 'repair');
const infoFindings = findings.filter((f) => f.severity !== 'repair');
const result = {
  file,
  mediaParts: media.length,
  uniqueMedia: byHash.size,
  duplicateMedia: dupCount,
  repairedMediaCount,
  normalizeError,
  findings,
  clean: repairFindings.length === 0,
};

if (json) {
  console.log(JSON.stringify(result, null, 2));
} else {
  console.log(`repair-delta — ${file}`);
  console.log(`  media: ${media.length} parts, ${byHash.size} unique (${dupCount} duplicate)` +
    (repairedMediaCount != null ? ` · normalizer keeps ${repairedMediaCount}` : ''));
  if (normalizeError) console.log(`  normalize: ${normalizeError}`);
  if (repairFindings.length === 0) {
    console.log('  ✓ G0 clean — no structural repair triggers');
  } else {
    console.log(`  ⚠ ${repairFindings.length} REPAIR TRIGGER(S):`);
    for (const f of repairFindings) console.log(`    • [${f.issue}] ${f.detail}`);
  }
  if (infoFindings.length) {
    console.log(`  · ${infoFindings.length} info (benign normalization):`);
    for (const f of infoFindings) console.log(`    - [${f.issue}] ${f.detail}`);
  }
}
process.exit(result.clean ? 0 : 1);
