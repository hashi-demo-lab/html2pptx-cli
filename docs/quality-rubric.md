---
title: "html2pptx Export Quality Rubric"
type: reference
status: active
date: 2026-06-18
related:
  - docs/plans/2026-06-18-002-feat-iterative-quality-improvement-plan.md
  - docs/prompts/iterative-quality-goal.md
  - docs/followup/analysis-visual-diff.md
---

# html2pptx Export Quality Rubric

A single, measurable scoring model for one exported `.pptx` versus its source
deck HTML. It is the shared scoring contract for the iterative
convert → score → improve loop (see the
[plan](./plans/2026-06-18-002-feat-iterative-quality-improvement-plan.md) and the
[`/goal` prompt](./prompts/iterative-quality-goal.md)).

The rubric is designed to be **mostly automatable** so the loop can run with
minimal human input, while flagging the few criteria that still need a human
spot-check.

---

## How scoring works

Scoring has two layers:

1. **Hard gates (G1–G4)** — binary, ship/no-ship. If any gate fails the deck is
   **Not shippable** regardless of the weighted score. Gates exist because some
   defects (corrupt file, text trapped in a raster, duplicated text) make a deck
   unusable even if it looks pixel-close.
2. **Weighted quality score (D1–D6)** — a 0–100 number that measures *how good*
   a shippable deck is. The loop optimizes this number while keeping all gates
   green.

A deck is summarized as:

```
Deck Quality = { gates: PASS|FAIL (G1..G4), score: 0–100, pass_rate@1%: P/N }
```

`pass_rate@1%` (slides under the 1% full-slide diff threshold) is the headline
acceptance metric carried from the original plan's success criteria; the 0–100
score is the gradient the loop climbs between pass-rate steps.

### Data sources

| Source | Produced by | Feeds |
|--------|-------------|-------|
| `report.json` | `html2pptx diff <html> <pptx> --keep <dir>` | G1 (indirect), D1 |
| per-slide `*-diff.png`, `*-browser.png`, `*-pptx.png` | same `--keep` run | D2, D3, D5 (manual/visual) |
| layer-decision log | `convert --keep` (`layer <id>: native|raster`) | D4 |
| `validatePptxOutput` result | `convert` pipeline / `scripts/validate-ooxml.mjs` | G1 |
| editability checklist | manual open in PowerPoint (or `scripts/score-deck.mjs` text-extract) | G2, G3, D2 |
| convert wall-clock + file size | `convert` run | D6 |

> **Oracle caveat.** The full-slide diff compares against a **LibreOffice** render,
> not PowerPoint. Treat D1 as a *regression gradient*, not ground truth — a slide
> can be visually fine in PowerPoint yet score imperfectly here. Never sacrifice a
> hard gate (e.g. delete editable text) to win D1 pixels.

---

## Hard gates (binary)

| Gate | Requirement | Measurement | Pass condition |
|------|-------------|-------------|----------------|
| **G1 — Valid OOXML** | PPTX opens in PowerPoint/LibreOffice with no repair prompt | `validatePptxOutput` (zip integrity, `[Content_Types].xml` overrides, relationship targets, slide IDs, no dangling `r:id`) | All checks pass |
| **G2 — Text editable (R5/R6)** | Every visible text string is a native, selectable text object; nothing legible exists *only* inside a raster image | Manual: select-all in PowerPoint; or text-extract from OOXML and diff against measured runs | 100% of source text strings present as native runs; 0 strings legible only in raster |
| **G3 — No double text** | No string is rendered twice (e.g. `::before` + injected span, or `<td>` + nested `.tag`) | Manual visual + duplicate-run detector over measured runs | 0 duplicated visible strings |
| **G4 — Converts clean & deterministic** | All slides convert without error; two runs on the same input produce byte-stable text/shape structure | `convert` exit 0; re-run and compare structural digest | Exit 0; structural digest stable |

A gate failure pins the report to **Not shippable** and the loop must treat
closing that gate as the highest-priority work item.

---

## Weighted dimensions (0–100)

| Dim | Dimension | Weight | Automatable? |
|-----|-----------|:------:|:------------:|
| D1 | Visual fidelity (full-slide diff) | 35 | ✅ fully |
| D2 | Text fidelity (position/typography) | 25 | ◑ semi |
| D3 | Component coverage & correctness | 20 | ◑ semi |
| D4 | Native-first ratio | 10 | ✅ fully |
| D5 | Decorative / raster quality | 6 | ◑ semi |
| D6 | Performance & footprint | 4 | ✅ fully |
| | **Total** | **100** | |

### D1 — Visual fidelity (35 pts) — automated

Per slide, map `diffPixelRatio` from `report.json` to a 0–5 band:

| Band | Slide diff ratio | Points |
|------|------------------|:------:|
| Excellent | ≤ 0.25% | 5 |
| Pass | ≤ 0.5% | 4 |
| Near | ≤ 1.0% | 3 |
| Drift | ≤ 2.0% | 2 |
| Poor | ≤ 4.0% | 1 |
| Broken | > 4.0% | 0 |

> **Tightened bar (2026-06-19):** cutoffs halved from the original rubric and the
> headline moved to `pass_rate@0.5%`, so a 2–4% diff no longer scores 2/5. Done
> now requires `pass_rate@0.5%` ≥ 92% **and** deck score ≥ 95/100.

```
D1 = ( Σ slide_band_points / (5 × slide_count) ) × 35
```

Report alongside D1: `pass_rate@1%` (count of slides with band ≥ Pass) and the
worst 5 slides by ratio. Baseline (2026-06-18): 1/27 pass, ratios 0.68%–8.87%,
→ D1 ≈ 0.46 × 35 ≈ **16/35**.

### D2 — Text fidelity (25 pts) — semi-automated

Position and typography accuracy of native runs vs browser layout. Score each
sub-criterion 0–5, average, scale to 25.

| Sub-criterion | What good looks like | Measure |
|---------------|----------------------|---------|
| Position | Run centroids within ±4 px of browser `getBoundingClientRect` | Compare measured runs vs emitted `a:off`; or visual ghosting in `*-diff.png` |
| Font family | Mapped to nearest available face; IBM Plex preserved where embedded | Inspect `a:latin@typeface` |
| Size | Within ±1 pt of `px × 0.75` | `a:rPr@sz` vs measured |
| Weight | Bold/semibold preserved | `a:rPr@b` |
| Color | Δ ≤ 2/255 per channel | `a:srgbClr@val` vs computed |
| Alignment | `text-align` + vertical anchor mapped; zero-inset body | `a:bodyPr`, `a:pPr@algn` |
| Transform | `text-transform: uppercase` applied (R8) | emitted `a:t` content |

The systemic 2–4% drift floor noted in `analysis-visual-diff.md` lives here;
closing it lifts D1 across *every* slide simultaneously.

### D3 — Component coverage & correctness (20 pts) — semi-automated

Each component type that appears in the deck is scored: **2 = correct**,
**1 = approximate (recognizable, detail drift)**, **0 = missing/wrong**. Average
over the types present, scale to 20.

| Component (R-ID) | Correct =  |
|------------------|-----------|
| Linear/radial gradient (R10/R11) | Smooth, no banding, right angle & stops |
| Rounded card + accent border (R12) | Geometry + fill + border present |
| Box shadow (R13) | Acceptable native or raster shadow |
| Data table / matrix (R14) | Cell text editable, header fill, highlight borders |
| SVG chart / icons (R15) | Geometry raster + native labels, no double text |
| Timeline (R16) | Spine gradient, nodes, ticks positioned |
| Layout grid / panels (R17) | Spatial relationships preserved |
| Tags / chips (R18) | Pill fill + text correct |
| Calculator default state (R19) | Bars/segments/labels at defaults |
| Pseudo-element decor (R20) | Stems/dots/grids present, not duplicated |

### D4 — Native-first ratio (10 pts) — automated

Editability/quality proxy: fraction of decomposable visual layers exported as
native OOXML rather than raster (R21/R22), from the layer-decision log.

```
D4 = ( native_layers / decomposable_layers ) × 10
```

Pure-raster decorations that have no native equivalent are excluded from the
denominator (they are not "decomposable").

### D5 — Decorative / raster quality (6 pts) — semi-automated

For layers that legitimately fall back to raster: capture sharpness (2×
`deviceScaleFactor`), no double-paint of overlapping siblings, gradient backgrounds
free of banding. Score 0–6 by visual inspection of `*-pptx.png` against
`*-browser.png` on hero/decorative slides (1, 6, 15, 23).

### D6 — Performance & footprint (4 pts) — automated

| | Full | Half | Zero |
|--|------|------|------|
| Convert wall-clock (27 slides) | ≤ 90 s → 2 | ≤ 180 s → 1 | > 180 s → 0 |
| Output size | ≤ 6 MB → 2 | ≤ 12 MB → 1 | > 12 MB → 0 |

Secondary by design — never trade fidelity for these points, but track them so a
fix that 10×'s runtime or file size is visible.

---

## Per-slide scorecard (template)

```
slide 25 "Maturity Matrix"
  D1 visual:      0/5   (7.53% — Broken)
  G2 editable:    FAIL  (cell text missing — only border rules rendered)
  G3 no-dupe:     PASS
  components:     table = 0 (missing)
  native ratio:   2/9 layers native
  notes:          table structure discovery → raster fallback w/ text excluded
  → top fix target this iteration
```

## Deck scorecard (template)

```
Deck Quality — out.pptx — 2026-06-18
  Gates:    G1 PASS · G2 FAIL · G3 FAIL · G4 PASS   → NOT SHIPPABLE
  Score:    D1 16/35 · D2 9/25 · D3 8/20 · D4 6/10 · D5 3/6 · D6 4/4 = 46/100
  pass_rate@1%: 1/27
  Worst 5: 9 (8.87) · 16 (7.95) · 17 (7.63) · 25 (7.53) · 20 (4.97)
  Blocking gates: G2/G3 (table text + double text)
```

---

## Aggregation reference

```
gates_pass   = G1 && G2 && G3 && G4
score        = D1 + D2 + D3 + D4 + D5 + D6        # 0–100
shippable    = gates_pass
headline      = pass_rate@1%
```

Loop objective: **all gates PASS**, then **maximize `score`**, with
`pass_rate@1%` as the milestone metric. See the plan for stopping criteria
(diminishing returns).
