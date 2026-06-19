# Quality loop — iteration log (append-only)

Branch: feat/quality-loop-2026-06-18 · Rubric: docs/quality-rubric.md

| # | Target | Metric before → after | Score Δ | Accept/Revert |
|---|--------|----------------------|---------|---------------|
| 0 | BASELINE (local fonts wired; scorer built) | D1 7.52/35, pass@1% 0/27, score 39.1/100 | — | baseline |
| 1 | Clear stale `data-html2pptx-layer-source` markers per decompose (capture mis-targeted earlier slide; dark full-bleed bg blanked to white) | slides 6/15/22/23 91%→0.55-2.04%; D1 7.52→10.63; pass@1% 0→1 | +3.11 | ACCEPT |
| 2a | (tried) clear stale `data-html2pptx-component-id` markers | byte-identical ratios — collision not manifesting on this fixture/order | 0.0 | REVERT (correct-but-latent; defer to 2nd-fixture hardening) |
| 2 | Append generic layers (incl. slide-root background) before components so the opaque root rect no longer paints over them | slides 2/11/16 91/9/8%→2.6/2.7/5.2% (band 0→2/2/1); D1 10.63→11.93 | +1.30 | ACCEPT |
| 3 | Clear stale `data-html2pptx-component-id` markers per discover (collision blanked component rasters; was masked by the z-order bug until iter 2) | pillar slides 8/9/10/12 ~9%→~2.5% (band 0→2); D1 11.93→14.26 | +2.33 | ACCEPT |

## Bar tightened (2026-06-19, user directive "make it harder to pass")
D1 cutoffs halved (Excellent ≤0.25 · Pass ≤0.5 · Near ≤1 · Drift ≤2 · Poor ≤4 · Broken >4%);
headline → pass_rate@0.5%; Done → pass@0.5% ≥92% AND score ≥95. pixelmatch unchanged (0.1).
Re-baselined under new bands: D1 14.26→7.26, score 45.84→38.84, pass@0.5% 0/27 (5 Broken, 17 Poor, 4 Drift, 1 Near).

| # | Target | Metric before → after | Score Δ | Accept/Revert |
|---|--------|----------------------|---------|---------------|
| 4 | Emit CSS letter-spacing as a:rPr@spc (was dropped; Carbon labels use tracking) | Σ diff-ratio 76.58%→73.60% (23 slides improved, 3 worse ≤0.035%); no band moved | bands tie, Σ ▼2.98% | ACCEPT (Σ-ratio guard) |
| 5 | (tried) emit browser cell padding as a:tc bodyPr insets (table text vertical drift) | Σ flat 0.00%; insets present (tIns=85725) but LibreOffice ignores a:tc bodyPr insets in native-table layout | 0.0 | REVERT (oracle-bound: correct for real PowerPoint, invisible to LO diff) |
| 6 | Declare canonical p/a/r namespaces on generated slides (root cause of PowerPoint repair prompt) + verifyNamespaceHygiene validation check + test | slide xmlns decls 120→3; Σ flat (render-neutral); validatePptxOutput now rejects the explosion | gate fix (PowerPoint validity) | ACCEPT |
| 7 | Canonicalize .rels serialization in writePackage (jszip): lib emitted <p0:Relationships> (prefixed, no xml-decl) — repair-class OPC defect below OpenXmlValidator scope. Add MS Open XML SDK validator tool (tools/ooxml-validate) + npm validate:openxml + extend verifyNamespaceHygiene to .rels | rels canonical; MS OpenXmlValidator 0 errors (Office2007-2021); render-neutral | repair/validation fix | ACCEPT |
| 8 | Strip ZIP directory entries from output package (jszip auto-adds folder entries `ppt/`, `ppt/media/` …; OPC has no dir parts; PowerPoint's strict OPC reader repairs over them — present in EVERY prior build). canonicalizePackage rebuilds the zip with files only, CT first. Add verifyNoDirectoryEntries gate. | dir entries 16→0; out.pptx now byte-structurally matches python-pptx clean output (101 entries); MS validator 0 errors | repair/zip-container fix | ACCEPT |
| 9 | Strip redundant [Content_Types] Overrides (lib adds a per-image png Override despite the png Default; real PowerPoint/python-pptx emit none). canonicalizeContentTypesXml drops Overrides whose ContentType == the extension Default. | overrides 67→38; package now byte-structurally identical to python-pptx clean output (same 101 parts, 0 dirs, 38 overrides, 0 MS errors) | repair/OPC | ACCEPT |
| A | Multi-line/<br> text: emit one run per visual line (Range.getClientRects) — title "AI ReadinessAssessment"→2 lines; slides 1/3/4/13 | slides 1/3/4/13 3.73/3.05/2.34/2.67%→2.40/2.66/2.13/2.26%; Σ 74→71% | ▼2.90% (9↑ 1↓) | ACCEPT (parallel agent A) |
| B | Tables: empty a:tbl cells (fills/borders only) + overlay editable text boxes at measured run coords (LO grows a:tbl rows → cumulative drift) | slide 25 5.68→3.96% (band 0→1); 16/17 5.22/4.55→5.66/4.81% (single-line regressed); Σ 71→70% | ▼1.01% (1↑ 2↓) | ACCEPT (parallel agent B); refine single-line 16/17 |
| C | (1) sanitizer allow `<input>`/`<output>` (was stripped → calc JS bailed → slide 21 blank bars/dashes); (2) geometry-gated `wrap='square'` for multi-line runs (was hardcoded `wrap='none'` → overflow on 20 + 2/4/5/8-12/13/19/26) | slide 21 5.30→3.41% (band 0→1); 20 4.38→4.17%; score 39.23→39.57, D1 7.52→7.78 | ▼1.89% (1↑ 0↓) | ACCEPT (parallel agent C) — strictly better, 0 worsened |
| D-exp | (REJECTED) Emit a:lnSpc/a:spcPts = run.h (full CSS line-height) on single-line text boxes to cancel the vertical ghost | Σ 68→74% (4↑ 23↓); LibreOffice/PPT don't half-leading-center a single line inside spcPts — the font-default line height is closer for most text | ▲6.35% | REVERT — do NOT globally match lnSpc to line-height; vertical model is already near-optimal |
| D | Tables (supersedes B overlay): pin a:tblPr "No Style, No Grid" (default style drew a dark grid); emit real IBM Plex Sans typeface + letter-spacing + tcPr marL/marR/marT from cell padding; keep in-cell a:tbl text; pill labels as centred deferred text boxes over the native pill | 16 5.66→2.47% (band 0→1), 17 4.81→2.11% (band 0→1), 25 3.96→3.75%; score 39.57→40.09, D1 7.78→8.30 | ▼6.11% (3↑ 0↓) | ACCEPT (parallel agent D). Agent independently tested B's overlay-all-text approach and confirmed it regresses (~7px high: td run box includes padding) — B reverted |
