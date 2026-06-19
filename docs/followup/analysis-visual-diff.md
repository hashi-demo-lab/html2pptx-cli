# Visual diff analysis — sample deck `out.pptx`

Pixel-level comparison of browser-rendered HTML vs LibreOffice-exported PPTX using the diff harness.

**Date:** 2026-06-18
**Fixture:** `fixtures/sample-deck/index.html`
**Output:** `out.pptx` (post-fix, 4.7 MB)
**Command:** `./bin/html2pptx diff fixtures/sample-deck/index.html out.pptx --keep diff-artifacts --threshold 0.01`
**Harness settings:** pixelmatch threshold 0.1, max diff pixel ratio 0.01 (1%)
**Artifacts:** `diff-artifacts/` (`report.json`, `report.txt`, per-slide browser/pptx/diff PNGs)

---

## Executive summary

**Result: FAIL — 1/27 slides pass (3.7%)**

Only slide 22 ("Thank You") is under the 1% diff threshold. All other slides fail, with diff ratios ranging from **1.5%** (slide 6) to **8.9%** (slide 9). Failures cluster into three themes:

1. **Systematic text position drift** — nearly every slide shows ghosting/doubling in diff PNGs, consistent with native text boxes offset from browser layout (font metrics, alignment, line spacing).
2. **Table / matrix content loss** — maturity matrix and gap tables show the highest diffs; matrix slide renders an empty table shell with horizontal rules only.
3. **Hero / gradient / decorative raster mismatch** — dark hero slides show background gradient banding, decorative grid/arc raster blur, and duplicate pseudo-element text.

Cross-reference: [analysis-text-fidelity.md](./analysis-text-fidelity.md) for root-cause mechanisms (double text, table partitioning, pseudo-elements).

---

## Per-slide results

| # | data-name | Pass | Diff pixels | Diff % | Severity |
|---|-----------|------|-------------|--------|----------|
| 1 | Title | FAIL | 33,911 | 3.68% | High |
| 2 | The Challenge | FAIL | 24,157 | 2.62% | Medium |
| 3 | Executive Summary | FAIL | 32,410 | 3.52% | High |
| 4 | Business Case | FAIL | 25,477 | 2.76% | Medium |
| 5 | AI Readiness Impact | FAIL | 32,374 | 3.51% | High |
| 6 | Findings | FAIL | 13,689 | 1.49% | Low |
| 7 | Capability Framework | FAIL | 19,230 | 2.09% | Medium |
| 8 | Automation Workflows | FAIL | 23,458 | 2.55% | Medium |
| 9 | Quality Standards | FAIL | 81,709 | **8.87%** | **Critical** |
| 10 | Security & Compliance | FAIL | 22,668 | 2.46% | Medium |
| 11 | Lifecycle Management | FAIL | 24,241 | 2.63% | Medium |
| 12 | Operational Excellence | FAIL | 22,175 | 2.41% | Medium |
| 13 | Guardrail Readiness | FAIL | 31,892 | 3.46% | High |
| 14 | Additional Scope | FAIL | 23,288 | 2.53% | Medium |
| 15 | Transformation | FAIL | 16,446 | 1.79% | Low |
| 16 | Gap Inventory | FAIL | 73,222 | **7.95%** | **Critical** |
| 17 | Gap Mapping | FAIL | 70,338 | **7.63%** | **Critical** |
| 18 | Timeline | FAIL | 24,117 | 2.62% | Medium |
| 19 | Business Benefits | FAIL | 24,685 | 2.68% | Medium |
| 20 | Module Authoring | FAIL | 45,826 | 4.97% | High |
| 21 | Business Value | FAIL | 32,506 | 3.53% | High |
| 22 | Thank You | **PASS** | 6,223 | 0.68% | — |
| 23 | Appendix | FAIL | 18,594 | 2.02% | Medium |
| 24 | Assessment Process | FAIL | 15,432 | 1.67% | Low |
| 25 | Maturity Matrix | FAIL | 69,434 | **7.53%** | **Critical** |
| 26 | Roadmap Detail | FAIL | 27,055 | 2.94% | Medium |
| 27 | Next Steps | FAIL | 20,349 | 2.21% | Medium |

---

## Featured slide analysis

Slides called out for manual inspection (mapped to actual indices in this deck):

| Requested | Actual slide | data-name |
|-----------|--------------|-----------|
| Hero 1 | 1 | Title |
| Radar 7 | 7 | Capability Framework |
| Timeline 19 | **18** | Timeline |
| Calculator 22 | **21** | Business Value |
| Matrix 26 | **25** | Maturity Matrix |

### Slide 1 — Title (`data-name="Title"`) — 3.68% FAIL

| Field | Detail |
|-------|--------|
| Failure types | Gradient banding; raster blur on decorative grid/arcs; text position; duplicate text; line-break spacing |
| Observations | Browser shows smooth blue→purple radial gradient with faint grid and concentric arc decoration. PPTX background is flatter with visible gradient banding. Title renders as "AI ReadinessAssessment" (missing space between words). Footer label "ASSESSED ACROSS" appears duplicated — native injected span overlaps `::before` pseudo text. Hero pillar chips show minor horizontal offset vs browser. |
| Severity | **High** — hero slide is visually prominent; duplicate label is obvious |
| Suggested fix | `src/compositor/native-mappers/linear-gradient.ts` (hero radial → native gradFill quality); `src/browser/content-inject.ts` + `src/browser/text-exclusion.ts` (suppress `::before` after inject); `src/text/textbox.ts` (line-break / word spacing for `<br>`); decorative `.hero-cover` background → verify raster DPI in `src/compositor/raster.ts` |

### Slide 7 — Capability Framework (`data-name="Capability Framework"`) — 2.09% FAIL

| Field | Detail |
|-------|--------|
| Failure types | SVG raster blur; text position; semi-transparent fill |
| Observations | Radar chart geometry (grid, target dashed polygon, current filled polygon) is present in PPTX but diff shows offset around axis labels and legend. Pillar list cards and scores are structurally correct; diff noise concentrates on radar SVG labels ("Automation", "Quality", etc.) and legend swatches. Semi-transparent blue fill on current polygon may differ between browser SVG and rasterized export. |
| Severity | **Medium** — layout readable; label alignment drift visible on close inspection |
| Suggested fix | `src/compositor/native-mappers/svg.ts` (radar raster + native label exclusion); `src/text/textbox.ts` (SVG `text-anchor` / alignment); verify AE2 path: labels native, geometry raster |

### Slide 18 — Timeline (`data-name="Timeline"`) — 2.62% FAIL

| Field | Detail |
|-------|--------|
| Failure types | Gradient spine; node position; text position; missing card shadow |
| Observations | Four phase cards and bullet lists are present. Timeline spine uses native linear gradient (blue→grey) but tick labels ("Month 0", "3", "6", "9", "12+") and numbered nodes show positional drift in diff. Browser uses colored segment overlay on axis; PPTX spine gradient may not match multi-stop CSS. Card drop shadows and left accent bars partially lost (native roundRects without shadow). |
| Severity | **Medium** |
| Suggested fix | `src/compositor/native-mappers/timeline.ts` (multi-stop spine gradient, node `%left` positioning); `src/compositor/native-mappers/layout-grid.ts` (card shadows / pillar accent bars); `src/text/textbox.ts` (tick label alignment) |

### Slide 21 — Business Value / calculator (`data-name="Business Value"`) — 3.53% FAIL

| Field | Detail |
|-------|--------|
| Failure types | Missing interactive chrome; text position; bar segment alignment; slider position |
| Observations | Calculator renders static default state (expected — no JS in LO). Range `<input type="range">` sliders appear as thin tracks + blue handles but handle positions and track styling differ from browser. Stacked calc bars ("Today · Manual" / "After · Agentic") present with correct segment colors; diff highlights bar width proportions and label alignment. KPI cards (`3 wks → 1.1 days`, `13x`, `3,100`, `1.8`) show text ghosting. Legend below bars misaligned. |
| Severity | **High** — complex interactive slide; multiple sub-component offsets accumulate |
| Suggested fix | `src/compositor/native-mappers/layout-grid.ts` (calc bar segments, slider thumb/track shapes); `src/compositor/component-discovery.ts` + `src/browser/export-prep.ts` (calculator `render()` default state); `src/compositor/native-mappers/tags.ts` (`.calc-tag` pills); `src/text/textbox.ts` (`<output>` value positioning) |

### Slide 25 — Maturity Matrix (`data-name="Maturity Matrix"`) — 7.53% FAIL

| Field | Detail |
|-------|--------|
| Failure types | **Missing element** (table cell text); missing header styling; missing highlight borders |
| Observations | **Critical regression.** Browser shows full 5×6 matrix with black header row, zebra rows, blue `mat-hit` cell outlines, and score column. PPTX shows only a white rounded container with thin horizontal grey lines — **no visible cell text, no header fill, no blue highlight borders.** Diff is dominated by the entire table content area. Consistent with table structure discovery failure → raster fallback with `th`/`td` text excluded, capturing only border rules. |
| Severity | **Critical** — slide is unusable for editing or presentation |
| Suggested fix | `src/compositor/native-mappers/table.ts` (`structureFromTableRuns`, `mat-hit` → `highlighted`); `src/text/measure.ts` (matrix cell measurement); `src/compositor/assemble.ts` (hybrid raster vs native table path); `src/text/table-text.ts` (cell run partitioning) |

---

## Worst offenders (beyond featured slides)

### Slide 9 — Quality Standards — 8.87% FAIL (highest)

| Failure types | Text position (global ghosting); panel layout drift; numbered rec circles offset |
| Severity | **Critical** |
| Suggested fix | `src/text/textbox.ts` (line metrics, alignment); `src/compositor/native-mappers/layout-grid.ts` (`.findings-recs` two-column panels); systemic font metric audit |

### Slide 16 — Gap Inventory — 7.95% FAIL

| Failure types | Double text on table tags; text position; pill overlap |
| Severity | **Critical** |
| Suggested fix | `src/text/measure.ts` + `src/text/textbox.ts` (nested `.tag` in `<td>` measured twice); `src/compositor/native-mappers/tags.ts`; `src/compositor/native-mappers/table.ts` |

### Slide 17 — Gap Mapping — 7.63% FAIL

| Failure types | Same as slide 16 — table + nested `.phase-tag` / `.tag` duplication |
| Severity | **Critical** |
| Suggested fix | Same table/tag partitioning fixes as slide 16 |

---

## Top 5 issues (by impact)

| Rank | Issue | Affected slides | Failure type | Fix area |
|------|-------|-----------------|--------------|----------|
| 1 | **Maturity matrix table text missing** | 25 | Missing element | `table.ts` structure discovery + hybrid raster fallback |
| 2 | **Table nested tag double text** | 9, 16, 17, 25 | Text position / duplicate | `measure.ts`, `textbox.ts`, `tags.ts` |
| 3 | **Global text position drift** | All 26 failing slides | Text position | `textbox.ts`, `coords.ts`, font metric mapping |
| 4 | **Hero pseudo-element duplicate label** | 1, 6, 15, 23 | Duplicate text / missing element | `content-inject.ts`, `text-exclusion.ts`, `export-prep.ts` |
| 5 | **Gradient / decorative raster quality** | 1, 6, 15, 23 | Gradient banding, raster blur | `linear-gradient.ts`, `raster.ts`, hero background layers |

---

## Systemic patterns

### Text position drift (all slides)

Diff PNGs show consistent red/orange ghosting on nearly every text element — browser reference and PPTX output are structurally similar but pixel-offset. Likely causes: PPT top-anchor vs browser baseline, missing text box insets, unmapped `text-align` / `letter-spacing`, and font substitution (Segoe UI vs browser stack). Even slide 22 (pass) at 0.68% still shows minor drift.

### Tables are the highest-variance component

Slides with `.data-table` rank 1st, 3rd, and 4th worst (9, 16, 17, 25). Table-specific paths bypass normal text fidelity rules: hardcoded cell typography in `table.ts`, nested tag duplication, and matrix hybrid raster that excludes cell text then fails to repaint it.

### Complex components approximate well but drift on details

Radar (7), timeline (18), and calculator (21) preserve information architecture in PPTX. Failures are sub-pixel positioning, gradient stops, shadows, and interactive chrome — not wholesale layout collapse (except matrix).

---

## Recommended next steps

1. **Unblock matrix (P0):** Fix `structureFromTableRuns` for `.matrix` tables; ensure cell text lands in native table or raster (not excluded-without-replacement).
2. **Stop double text in tables (P0):** Skip nested tag measurement inside `table.data-table` cells.
3. **Font metric pass (P1):** Map alignment, line spacing, and inset to reduce global 2–4% drift floor.
4. **Hero pseudo suppression (P1):** Hide `::before` content after `injectKnownContent`.
5. **Re-run diff after fixes:** Target ≤1% on slides 1, 7, 18, 21, 25 as acceptance gate.

---

## Artifact reference

```
diff-artifacts/
  report.json          # machine-readable per-slide pass/fail
  report.txt           # human-readable summary
  slide-NN-<slug>-browser.png
  slide-NN-<slug>-pptx.png
  slide-NN-<slug>-diff.png
  pptx/                # intermediate LO exports
```
