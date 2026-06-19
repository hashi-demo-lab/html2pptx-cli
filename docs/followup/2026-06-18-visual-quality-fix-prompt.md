# Visual Quality Fix Prompt — sample deck

**Date:** 2026-06-18
**Branch:** `feat/html-to-pptx-cli`
**Baseline output:** `out.pptx` (~4.7 MB, post NoNamespace OPC fix, commit `8155ab4`)
**Analysis inputs:** `analysis-visual-diff.md`, `analysis-text-fidelity.md`, `analysis-compositor-layers.md`, `analysis-sample-slides.md`

---

## 1. Context

The HTML-to-PPTX CLI converts the vendored sample deck (`fixtures/sample-deck/index.html`, 27 slides) to editable 16:9 PowerPoint. The recent **NoNamespace.name serialization fix** (`8155ab4`) restored OPC validity — `out.pptx` opens in PowerPoint/LibreOffice without repair prompts, and `validateOutputPptx` passes.

**Visual quality remains far below acceptance.** Full-slide diff at threshold 0.01 reports **1 / 27 slides passing** (only slide 22 “Thank You” at 0.675%). Worst offenders: slide 9 Quality Standards (8.866%), slide 16 Gap Inventory (7.945%), slide 25 Maturity Matrix (7.534%). AE1–AE6 manual checks are expected to fail on hero, timeline, matrix, and double-text cases.

This document synthesizes parallel analysis tracks into a **copy-paste agent prompt** to close the visual gap while preserving R5/R6 text editability.

---

## 2. Observed issues (prioritized)

### P0 — Correctness blockers (fix first)

| ID | Issue | Diff / AE impact | Primary files |
|----|-------|------------------|---------------|
| P0-1 | **Raster capture is composited, not layer-isolated** — overlapping full-slide / subtree PNGs double-paint | All slides with stacked layers; AE1 hero | `raster.ts`, `assemble.ts` |
| P0-2 | **Pseudo-element bounds use host `getBoundingClientRect()`** — stems, bullets, dot grids clipped/wrong | AE1 `::after` mask, AE3 stems, slide 20 | `decompose.ts` |
| P0-3 | **Component `meta` never populated** — `layout-grid`, `timeline`, `calc` mappers emit empty shapes → full raster | Slides 2–5, 13, 18–21, 24, 26–27; AE3, AE4 | `component-discovery.ts`, `assemble.ts` |
| P0-4 | **Hybrid double-render** — native shapes + `rasterizeSubtree` both appended (timeline spine + full timeline PNG) | AE3, challenge tiles | `assemble.ts`, `timeline.ts`, `layout-grid.ts` |
| P0-5 | **Hero `::before` text duplicates native overlay** — pseudo not hidden after KTD7 inject | AE1, AE6 slide 1 | `content-inject.ts`, `text-exclusion.ts`, `export-prep.ts` |
| P0-6 | **Table cell + nested tag double text** — `<td>` and inner `.tag` both measured/exported | AE5, slides 16–17, 25 | `measure.ts`, `appendTextRuns`, `tags.ts` |
| P0-7 | **Findings/recs slides uncatalogued** — `column-count:2`, rec cards, takeaway bars fall through generic decompose | Slides 8–12, 14; **8.9% diff** on slide 9 | `decompose.ts`, new mapper or registry entry |
| P0-8 | **Table styling fidelity** — `mat-hit` ignored, hardcoded cell typography, hybrid matrix raster | AE5; **7.5–8.0% diff** slides 16, 17, 25 | `table.ts`, `table-text.ts` |
| P0-9 | **Multi-shape components skip per-layer diff** — incorrect native output accepted silently | Gradient cards, grids when meta added | `assemble.ts`, `per-layer.ts` |
| P0-10 | **Icon-only raster retry can re-expose text** — `revertTextExclusion` on misclassified clips | AE6 sporadic | `raster.ts`, `assemble.ts` |

### P1 — Visual likeness gaps

| ID | Issue | Impact | Primary files |
|----|-------|--------|---------------|
| P1-1 | Box shadow: first shadow only, spread ignored; `--elev` 3-layer stack unmappable | R12/R13; cards slides 2–21 | `shadow.ts`, `css-utils.ts` |
| P1-2 | ~10 sample-deck pseudo patterns missing (stems, bullets, swatches) beyond hero pillars | R20; AE3, slide 20, calc | `content-inject.ts`, `decompose.ts`, `raster.ts` |
| P1-3 | Hero multi-layer backgrounds — overlapping full-slide `complex` rasters | AE1 (3.68% diff) | `decompose.ts`, `raster.ts` |
| P1-4 | Text alignment / anchor not mapped (`textAlign`, SVG `text-anchor`) | AE2 labels, matrix scores | `textbox.ts`, `sp-tree.ts`, `measure.ts` |
| P1-5 | Font family / letter-spacing not exported (IBM Plex → Calibri drift) | R7 widespread | `measure.ts`, `textbox.ts`, `table.ts` |
| P1-6 | Injected hero label position ≠ `::before` flex layout | AE1 text position | `content-inject.ts` |
| P1-7 | `column-count:2` findings lists — per-`<li>` boxes don't preserve columns | Findings slides | `measure.ts`, `textbox.ts` |
| P1-8 | Component overlap — inner `.tile-ic` + outer `.quad` both rasterize | Slide 2 | `assemble.ts`, `component-discovery.ts` |
| P1-9 | Per-layer diff false-fails thin layers (3px spine, hero-mark) due to EMU rounding | Native vs raster decisions | `per-layer.ts`, `coords.ts` |
| P1-10 | Registry gaps: split-summary, pillar-list, before-after, takeaway, outcome-row | Slides 3, 7, 20, 26, many | `component-registry.ts` |

### P2 — Polish / safety nets

| ID | Issue | Impact | Primary files |
|----|-------|--------|---------------|
| P2-1 | Uppercase transform not applied in table cell path | R8 incomplete | `table.ts`, `textbox.ts` |
| P2-2 | Table cell sz/color hardcoded, not from measured runs | R7/R14 matrix density | `table.ts` |
| P2-3 | `parseCssColor` rgb-only silent default | Occasional wrong colors | `textbox.ts` |
| P2-4 | `appendTableCellRuns` no-op — undiscovered tables lose text | R5 edge case | `table-text.ts` |
| P2-5 | Border-top pillar accents only in layout-grid when meta present | Roadmap/gap-map | `layout-grid.ts`, `decompose.ts` |
| P2-6 | Component Catalog slide indices off-by-one vs fixture | Test/doc drift | docs only |

**Issue counts:** P0 = 10, P1 = 10, P2 = 6 (**26 total**)

---

## 3. Root cause hypotheses (code paths)

```mermaid
flowchart TB
  subgraph measure [Text path]
    M[measureSlideText] --> E[applyTextExclusion]
    I[injectKnownContent] --> M
    E --> R[raster / decompose capture]
    M --> T[appendTextRuns / table mapper]
  end

  subgraph visual [Visual path]
    D[discoverComponents] -->|no meta| LG[layout-grid / timeline stubs]
    D --> A[assemble.processComponent]
    DEC[decomposeSlide] --> A
    A -->|native| N[native mappers]
    A -->|rasterizeSubtree| R
    N -->|shapes.length !== 1| SKIP[skip per-layer diff]
    DEC -->|pseudo bounds = host rect| WRONG[wrong clip boxes]
    R -->|screenshotClip composited| DOUBLE[double-paint PNGs]
  end

  DOUBLE --> OUT[out.pptx visual drift]
  SKIP --> OUT
  LG --> OUT
  WRONG --> OUT
  T -->|duplicate td + tag| OUT
  I -->|pseudo not hidden| OUT
```

| Hypothesis | Mechanism | Evidence |
|------------|-----------|----------|
| **H1: Composited raster stacking** | Each layer PNG captures viewport clip after text hide only; siblings remain visible → z-ordered PNGs re-stack overlapping pixels | `raster.ts` `screenshotClip`; no sibling hide; AE1 two full-slide layers |
| **H2: Dead native mappers** | `discoverComponents()` returns bounds/classes; `meta.cards/nodes/bars` never filled → `layout-grid.ts` returns `{ shapes: [] }` → adaptive full-subtree raster | Integration logs; empty shape tests |
| **H3: Hybrid overlay duplication** | `processComponent`: append native then always raster when `rasterizeSubtree: true` without subtracting native coverage | `timeline.ts` always sets flag; darker spine |
| **H4: Text measurement granularity** | `isLeafTextElement` treats `th`/`td` as atomic; nested `.tag` spans also leaves → two export targets for same glyph | Gap/matrix slides |
| **H5: Pseudo lifecycle gap** | KTD7 inject adds DOM span but `applyTextExclusion` doesn't suppress `::before`/`::after` paint | Slide 1 “Assessed across” |
| **H6: Table native stub** | `structureFromTableRuns` ignores `mat-hit`, uses fixed sz/color; matrix forces raster overlay | 7.5%+ diff on table slides |
| **H7: Uncatalogued layouts** | Findings/recs, split-summary, ba-col have no registry → fragmented generic layers | Slide 9 worst diff |

---

## 4. Fix prompt (copy-paste for agent)

```
You are fixing visual quality for html2pptx-cli sample deck conversion on branch feat/html-to-pptx-cli.

## Goal
Raise full-slide visual diff pass rate from 1/27 to ≥24/27 at threshold 0.01, while passing AE1–AE6 manual checks and validateOutputPptx on every convert.

Baseline: out.pptx opens correctly post NoNamespace fix (8155ab4) but 26/27 slides fail diff. Only slide 22 "Thank You" passes.

Read first:
- docs/followup/analysis-visual-diff.md
- docs/followup/analysis-text-fidelity.md
- docs/followup/analysis-compositor-layers.md
- docs/followup/analysis-sample-slides.md
- docs/plans/2026-06-18-001-feat-html-to-pptx-cli-plan.md (R9–R20, AE1–AE6, KTD13–KTD14)

## Phase 1 — P0 compositor correctness (do first, commit incrementally)

### 1A. Layer-isolated raster capture
Files: src/compositor/raster.ts, src/browser/capture.ts, src/compositor/assemble.ts

Before screenshotClip for a layer, hide other decomposed visual layers (track layer element selectors + bounds from decompose). Prefer element.screenshot() on the target node when possible. For overlapping full-slide `complex` layers on `.slide.hero`, collapse to a single background raster instead of stacking identical bounds.

Add unit test: two overlapping solid rects → output PNG alpha should not double-darken overlap vs single-layer reference.

### 1B. Pseudo-element bounds
Files: src/compositor/decompose.ts

For `::before`/`::after` layers, compute bounds from getComputedStyle pseudo width/height/top/left relative to stage, not host getBoundingClientRect(). Cover: .tl-card::before stems, .ba-col li::before bullets, .slide.title-slide.hero::after dot grid.

Add decompose test with positioned pseudo fixture.

### 1C. Component meta enrichment
Files: src/compositor/component-discovery.ts (or new enrich-meta.ts called from assemble.ts)

Browser-side evaluate to populate spec.meta:
- layout-grid: cards[] {x,y,w,h, pillar?, borderTop?} from .card/.tile/.step children
- timeline: nodes[] {x,y,r,label}, axisBounds from .timeline-axis::before
- calculator: bars[] {x,y,w,h,color} from .cbar-seg at default slider state

Wire through enrichComponentSpec like table runs. Verify layout-grid.ts and timeline.ts emit native shapes when meta present.

### 1D. Fix hybrid double-render
Files: src/compositor/assemble.ts, native-mappers/timeline.ts, layout-grid.ts

When rasterizeSubtree is true:
- Option A: skip native shapes fully covered by raster bounds, OR
- Option B: raster decorations-only clip (exclude native spine/nodes region), OR
- Option C: set rasterizeSubtree false when native shapes.length > 0 and diff passes

Timeline: native spine + nodes when meta present; raster only stems/ticks/cards chrome not reproduced natively.

### 1E. Per-layer diff for multi-shape components
Files: src/compositor/assemble.ts, src/diff/per-layer.ts

Diff composite native group (throwaway group slide) vs browser crop, not skip when shapes.length > 1.

## Phase 2 — P0 text fidelity (AE6)

### 2A. Suppress pseudo after KTD7 inject
Files: src/text/content-inject.ts, src/browser/export-prep.ts, src/browser/text-exclusion.ts

After injectKnownContent on .hero-pillars, hide ::before via export CSS (content:none / visibility:hidden). Position injected span using pseudo probe bounds, not firstChild flex insertion.

### 2B. Dedupe table vs nested tag measurement
Files: src/text/measure.ts, src/text/textbox.ts, src/compositor/assemble.ts

Skip leaf measurement for .tag/.phase-tag/.calc-tag inside table.data-table cells (table owns cell text). Or exclude tag runs in appendTextRuns when contained in discovered table bounds.

### 2C. Table native fidelity for AE5
Files: src/compositor/native-mappers/table.ts, src/text/measure.ts

- Read mat-hit class → highlighted flag on TextRun / TableCellData
- Shared run→a:rPr helper (font size, color, weight, uppercase via formatTextRunContent) for textbox.ts AND table.ts
- Map measured column widths from cell w
- Reduce matrix reliance on hybrid raster once native styling passes diff

### 2D. Safe icon-only raster
Files: src/compositor/raster.ts

Never revert global text exclusion for subtree capture unless clip provably contains no measured text nodes. Re-hide measured nodes inside clip before screenshot.

## Phase 3 — P1 catalog + layout (target worst diff slides)

### 3A. Findings/recs mapper OR improved decompose
Files: new src/compositor/native-mappers/findings-recs.ts OR decompose.ts + component-registry.ts

Handle .findings-recs (column-count:2 ul), .rec-card rows, .rec-num circles, .takeaway bar on slides 8–12, 14. Register in component-registry.ts.

### 3B. Text alignment + typography
Files: src/text/measure.ts, src/text/textbox.ts, src/pptx/sp-tree.ts, table.ts

Map textAlign → a:pPr algn; SVG text-anchor; bodyPr anchor for centered cells. Capture fontFamily; emit typeface when IBM Plex mapped.

### 3C. Shadow / elevation policy
Files: src/compositor/native-mappers/shadow.ts

If box-shadow has >1 layer or non-zero spread, skip native shadow → include in layer raster (after H1 isolation fix). Document --elev handling.

### 3D. Component overlap resolution
Files: src/compositor/assemble.ts, component-discovery.ts

Process inner SVG (.tile-ic) before outer (.quad); exclude inner bounds from outer raster. Or single raster at outer root.

## Phase 4 — P2 safety nets
- Implement appendTableCellRuns fallback for orphan table runs (table-text.ts)
- Extend parseCssColor for hex/hsl
- Registry entries for split-summary, pillar-list, before-after, takeaway (or document intentional raster)

## Test scenarios (must pass)

Unit:
- npm run test:unit (all existing + new decompose/raster/text/table tests)

Integration:
- npm run build && ./bin/html2pptx convert fixtures/sample-deck/index.html -o out.pptx
- validateOutputPptx passes (no NoNamespace=, opens via OpenXmlSdkTs)

Visual diff:
- ./bin/html2pptx diff fixtures/sample-deck/index.html out.pptx --keep diff-artifacts --threshold 0.01
- Target: ≥24/27 pass; slides 9, 16, 17, 25 must improve from ~8% to <1%

Manual AE checks (PowerPoint):
- AE1 slide 1: hero gradient likeness; title/client/pillar labels editable; single "Assessed across"
- AE2 slide 7: radar visual match; axis/pillar text editable; no double labels in PNG
- AE3 slide 18: spine gradient; phase titles/bullets editable; no double spine
- AE4 slide 21: calculator bars at defaults; numeric labels editable
- AE5 slide 25: matrix highlights; all cell text editable; no duplicate tags
- AE6 any 3 slides: all text selectable without ungrouping images

Regression artifacts to inspect:
- diff-artifacts/slide-09-quality-standards-diff.png
- diff-artifacts/slide-16-gap-inventory-diff.png
- diff-artifacts/slide-25-maturity-matrix-diff.png
- diff-artifacts/slide-01-title-diff.png
- diff-artifacts/slide-18-timeline-diff.png

## Constraints
- Preserve R5/R6: text never only in raster
- Commit incrementally with conventional commits; one concern per commit when practical
- Minimal diffs; match existing code style
- Do not regress OPC validity (8155ab4 fix)
```

---

## 5. Parallel work breakdown (optional)

If splitting across agents, use **non-overlapping file ownership** per phase:

| Track | Owner files | Depends on | Delivers |
|-------|-------------|------------|----------|
| **A — Raster isolation** | `raster.ts`, `capture.ts`, `assemble.ts` (layer loop only) | — | H1 fix, overlap collapse |
| **B — Decompose + pseudo** | `decompose.ts`, tests | — | H2 bounds, pseudo boxes |
| **C — Meta enrichment** | `component-discovery.ts`, new `enrich-meta.ts`, `layout-grid.ts`, `timeline.ts` | — | H2 native shapes |
| **D — Hybrid assembly** | `assemble.ts` (processComponent), `per-layer.ts` | A | H3, multi-shape diff |
| **E — Text dedupe + pseudo** | `measure.ts`, `content-inject.ts`, `text-exclusion.ts`, `export-prep.ts` | — | H4, H5 |
| **F — Table fidelity** | `table.ts`, `table-text.ts`, shared typography helper | E partial | H6, AE5 |
| **G — Findings mapper** | new `findings-recs.ts`, `component-registry.ts` | A, D | Slide 9 cluster |
| **Integrator** | merge, full convert, diff, AE manual pass | all | ship |

**Integration order:** A + B + C + E in parallel → D → F + G → integrator full diff.

---

## 6. Verification checklist

### Automated

- [ ] `npm run typecheck` clean
- [ ] `npm run test:unit` clean
- [ ] `npm run build` succeeds
- [ ] `./bin/html2pptx convert fixtures/sample-deck/index.html -o out.pptx` exits 0
- [ ] `validateOutputPptx(out.pptx)` — no `NoNamespace=`, valid OPC, reopen OK
- [ ] `./bin/html2pptx diff fixtures/sample-deck/index.html out.pptx --threshold 0.01` — ≥24/27 pass
- [ ] Slides 1, 7, 9, 16, 17, 18, 21, 25 each `<1%` diff ratio (down from 2–9%)
- [ ] Raster text-centroid alpha tests pass (slides 1, 7, 22) — no text in PNG layers

### Manual (PowerPoint)

- [ ] **AE1** slide 1 — hero gradient + grid; all text editable; no duplicate pillar label
- [ ] **AE2** slide 7 — radar likeness; labels editable; no ghost text in chart image
- [ ] **AE3** slide 18 — timeline spine/nodes/cards; phase text editable
- [ ] **AE4** slide 21 — calculator default state; bar colors/widths; output labels editable
- [ ] **AE5** slide 25 — matrix `mat-hit` highlights; dense type readable; no duplicate tag strings
- [ ] **AE6** — random 3 slides: every visible string editable without ungrouping

### Regression guards

- [ ] No new duplicate `r:id` or missing Content_Types overrides
- [ ] Slide 22 still passes diff (~0.7%)
- [ ] File size not ballooning (>2× raster bloat vs 4.7 MB baseline without justification)

---

## References

| Doc | Purpose |
|-----|---------|
| [analysis-visual-diff.md](./analysis-visual-diff.md) | Per-slide diff % and top 5 failure clusters |
| [analysis-text-fidelity.md](./analysis-text-fidelity.md) | R5–R8, AE2/5/6 text path gaps |
| [analysis-compositor-layers.md](./analysis-compositor-layers.md) | Native vs raster, pseudo, hybrid issues |
| [analysis-sample-slides.md](./analysis-sample-slides.md) | 27-slide inventory and registry gaps |
| [Plan AE1–AE6](../plans/2026-06-18-001-feat-html-to-pptx-cli-plan.md) | Acceptance examples and requirements |
