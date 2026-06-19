---
title: "feat: iterative visual-quality improvement loop"
type: feat
status: proposed
date: 2026-06-18
origin: docs/followup/analysis-visual-diff.md
related:
  - docs/quality-rubric.md
  - docs/prompts/iterative-quality-goal.md
  - docs/followup/2026-06-18-visual-quality-fix-prompt.md
  - docs/plans/2026-06-18-001-feat-html-to-pptx-cli-plan.md
---

# feat: iterative visual-quality improvement loop

## Summary

Drive html2pptx export quality from its current baseline (**1/27 sample-deck slides
pass** the 1% full-slide diff gate) to a high-fidelity, shippable deck through a
**measured, regression-guarded loop**: convert → score against the
[Quality Rubric](../quality-rubric.md) → implement the single
highest-impact improvement → re-convert → re-score → keep-or-revert → commit,
repeated until **diminishing returns across the entire rubric**.

This plan defines the methodology, validation strategy, prioritization, tooling,
and the quantitative stopping criterion. The executable loop is encoded as a
self-contained prompt in [`docs/prompts/iterative-quality-goal.md`](../prompts/iterative-quality-goal.md).

---

## Problem Frame

The v1 compositor produces a structurally valid deck but visual fidelity is far
below target. Per `analysis-visual-diff.md`:

- **1/27 slides** under the 1% threshold; failing ratios **1.49%–8.87%**.
- Failures cluster: (1) systemic **text position drift** (every slide), (2)
  **table/matrix text loss & double text** (slides 9, 16, 17, 25), (3)
  **hero gradient/decorative raster** + duplicate pseudo-element text.

Ad-hoc fixing risks whack-a-mole: improving one slide can regress another, and
"looks better" is not measurable. This plan replaces that with a scored loop and
a hard regression guard.

## Goals & Non-Goals

**Goals**
- A repeatable, mostly-automated scoring pass (the rubric) producing a deck score
  + per-slide scorecard + machine-readable artifact.
- A loop that converges on quality with an explicit, defensible stop condition.
- A regression guard: **no accepted change may drop the deck score or regress a
  passing slide.**

**Non-Goals**
- Replacing the LibreOffice diff oracle (tracked separately as a strategic bet —
  see `architecture-reliability-2026-06-18.md`). We mitigate, not solve, oracle
  mismatch here.
- Pixel-perfection. Cross-renderer diffs never hit 0%; the target is the rubric,
  not a flawless diff.

---

## Methodology — the convert/score/improve loop

```mermaid
flowchart TB
  Base[Baseline: convert + score → record rubric] --> Select[Select lowest-scoring\ndimension/slide above a gate]
  Select --> Fix[Implement ONE targeted change]
  Fix --> Build[Build + unit gate green]
  Build --> Reconv[Re-convert fixture]
  Reconv --> Score[Re-score rubric]
  Score --> Guard{Score up AND\nno slide regressed\nAND gates held?}
  Guard -->|yes| Commit[Commit improvement\n+ update scorecard]
  Guard -->|no| Revert[Revert change\nmark approach dead]
  Commit --> Stop{Diminishing\nreturns?}
  Revert --> Stop
  Stop -->|no| Select
  Stop -->|yes| Done[Freeze + final report]
```

**Prioritization within an iteration** (highest expected score delta first):
1. **Any failing hard gate** (G1–G4) — a NOT-SHIPPABLE deck outranks all D-points.
2. **Systemic dimensions** that lift many slides at once (D2 text-metric floor
   improves D1 on *all* slides) before per-slide cosmetic work.
3. **Worst single slide** by D1 band (currently 9 → 16 → 17 → 25).
4. **Component classes** missing/wrong across multiple slides (tables, tags).

This ordering comes straight from the rubric's weights and the "Top 5 issues"
table in `analysis-visual-diff.md`.

## Validation strategy

- **Automated oracle:** `html2pptx diff fixtures/sample-deck/index.html out.pptx
  --keep diff-artifacts --threshold 0.01` → `report.json` drives D1/D4/D6.
- **Regression guard (hard rule):** after each change, recompute the rubric. A
  change is accepted **only if** deck score is ≥ previous **and** no slide's D1
  band dropped **and** all hard gates remain PASS. Otherwise revert.
- **Unit gate:** `npm run typecheck && npm run test:unit` must stay green for any
  committed change (catches OOXML/coords/contract regressions).
- **Manual acceptance (periodic):** spot-check AE1–AE6 slides in real PowerPoint
  at phase boundaries — the LibreOffice oracle cannot see "opens without repair"
  nuances or true font rendering.
- **Oracle-mismatch mitigation:** when a slide stalls at a low non-zero diff with
  no visible defect in PowerPoint, record it as *oracle-bound* and stop spending
  iterations on it (prevents overfitting to LibreOffice quirks).

## Stopping criterion — diminishing returns

Stop the loop when **either**:

1. **Target met:** all hard gates PASS **and** `pass_rate@1%` ≥ 25/27 (≥ 92%)
   **and** deck score ≥ 90/100; **or**
2. **Diminishing returns:** over **3 consecutive accepted iterations**, the total
   deck-score gain is **< 1.0 point** *and* no hard gate is still failing *and*
   the remaining gap is dominated by *oracle-bound* slides (low diff, no visible
   PowerPoint defect).

When the loop stops, emit a final report: rubric scorecard, per-slide deltas vs
baseline, list of oracle-bound residuals, and any deferred structural bets.

---

## Phased delivery & target gates

| Phase | Focus (rubric driver) | Exit gate |
|-------|----------------------|-----------|
| **P0 — Tooling** | Build the scorer; capture baseline | `scripts/score-deck.mjs` emits deck + per-slide scorecard from `report.json` + layer log; baseline recorded |
| **P1 — Close hard gates** | G2/G3: matrix table text, table/tag double text, hero `::before` duplication | G1–G4 all PASS (deck becomes *shippable*); worst-slide ratio < 5% |
| **P2 — Systemic text floor** | D2: alignment, line/letter spacing, zero-inset `a:bodyPr`, font mapping | Median slide diff < 2%; D2 ≥ 18/25 |
| **P3 — Per-component** | D3/D5: gradients/banding, table styling, radar labels, timeline spine, calculator | Featured slides (1,7,18,21,25) ≤ 1.5%; D3 ≥ 16/20 |
| **P4 — Convergence** | Push pass-rate; mop up worst remaining | `pass_rate@1%` ≥ 92%; score ≥ 90; stop on diminishing returns |

Phases map onto the rubric dimensions and the documented failure clusters, so
progress is always attributable to a metric.

## Implementation Units

### U1. Deck scorer + baseline
**Goal:** `scripts/score-deck.mjs` reads `report.json` + the `convert --keep`
layer-decision log and emits the rubric's deck scorecard + per-slide scorecard
(JSON + text). Wire `--keep` artifacts as the contract. Record the 2026-06-18
baseline in `docs/followup/`.
**Files:** `scripts/score-deck.mjs`, `docs/followup/quality-baseline-2026-06-18.md`.

### U2. Regression-guarded loop harness
**Goal:** a thin runner (script or the `/goal` prompt + agent loop) that executes
one iteration: convert → score → compare to last accepted → accept/revert →
commit. Encodes the accept rule and the diminishing-returns stop check.
**Files:** `docs/prompts/iterative-quality-goal.md` (authored), optional
`scripts/quality-loop.mjs`.

### U3. Hard-gate closers (P1)
**Goal:** matrix cell-text path, nested-tag double-text suppression, `::before`
suppression after inject. (Cross-ref `2026-06-18-visual-quality-fix-prompt.md`
P0-5/P0-6/P0-8.)
**Files:** `src/compositor/native-mappers/table.ts`, `src/text/measure.ts`,
`src/text/table-text.ts`, `src/text/content-inject.ts`,
`src/browser/text-exclusion.ts`.

### U4. Systemic text-fidelity pass (P2)
**Goal:** zero-inset body, alignment/letter-spacing mapping, line metrics, font
mapping/embedding decision.
**Files:** `src/text/textbox.ts`, `src/coords.ts`, `src/text/measure.ts`.

### U5. Per-component fidelity (P3)
**Goal:** gradient quality, table styling/highlights, SVG label exclusion,
timeline spine + nodes, calculator default-state segments.
**Files:** `src/compositor/native-mappers/*`, `src/compositor/raster.ts`.

---

## Risks & Mitigations

| Risk | Mitigation |
|------|------------|
| Oracle mismatch (LibreOffice ≠ PowerPoint) | D1 is a gradient not truth; *oracle-bound* tagging; periodic manual PowerPoint check |
| Overfitting to the fixture | Keep gates + D2/D4 (renderer-agnostic) weighted high; add a 2nd fixture before declaring done |
| Regression whack-a-mole | Hard accept rule: no slide band may drop; unit gate must stay green |
| Score gaming (deleting hard content to win pixels) | Hard gates G2/G3 cap the score; native-first D4 rewards editable output |
| Loop never converges | Explicit diminishing-returns stop; per-iteration single-change discipline |

## Success Criteria

- Scorer + baseline committed; every iteration is attributable to a rubric delta.
- All hard gates PASS (deck *shippable*).
- `pass_rate@1%` ≥ 92% **or** documented oracle-bound residuals only.
- Deck score ≥ 90/100, converged on diminishing returns.
- Unit gate green throughout; no regressed slide in the accepted history.
