---
title: "/goal — iterative html2pptx export-quality loop"
type: prompt
status: active
date: 2026-06-18
related:
  - docs/quality-rubric.md
  - docs/plans/2026-06-18-002-feat-iterative-quality-improvement-plan.md
---

# /goal — Iterative export-quality loop

> Paste this whole file as the goal for an autonomous loop runner (ralph-loop,
> lfg, or a manual agent session). It is self-contained: it defines the goal, the
> scoring procedure, the accept/revert rule, the guardrails, and the stop
> condition. The scoring contract is [`docs/quality-rubric.md`](../quality-rubric.md);
> the methodology is the
> [improvement plan](../plans/2026-06-18-002-feat-iterative-quality-improvement-plan.md).

---

## GOAL

Raise the visual + structural quality of the html2pptx export of the vendored
Pickles deck to **shippable, high-fidelity** output, measured by the Quality
Rubric, and **keep going until diminishing returns across the entire rubric** —
not just one slide. Optimize the rubric, never game it.

**Done = all hard gates PASS, `pass_rate@0.5%` ≥ 92%, deck score ≥ 95/100, and the
last 3 accepted iterations added < 1.0 total points with only oracle-bound
residuals remaining.** (Bar tightened 2026-06-19; see the rubric's D1 band table.)

## OPERATING LOOP

Repeat one iteration at a time. **One change per iteration.** Never batch
unrelated fixes — it makes the score un-attributable and breaks the regression
guard.

1. **Baseline / re-score.** Build, then convert + score (see SCORING). Record the
   deck scorecard as `LAST_ACCEPTED` if this is the first run.
2. **Select the target.** Pick the single highest-impact work item, in this
   priority order:
   1. Any **failing hard gate** (G1–G4) — a Not-shippable deck outranks everything.
   2. A **systemic dimension** that lifts many slides at once (usually D2 text
      metrics → improves D1 on every slide) before per-slide cosmetics.
   3. The **worst slide** by D1 band.
   4. A **component class** wrong across multiple slides (tables, tags, gradients).
   State the chosen target and the expected rubric delta before editing.
3. **Implement ONE targeted change** in `src/…`. Keep it minimal and local.
4. **Prove it builds clean:** `npm run typecheck && npm run test:unit` must pass.
   If a behavior changed, add/adjust a unit test.
5. **Re-convert + re-score** the full fixture.
6. **Accept or revert** (see ACCEPT RULE).
   - Accept → commit (see COMMIT), set `LAST_ACCEPTED` to the new scorecard.
   - Revert → `git checkout -- <files>`, record the approach as dead (don't retry
     the same idea), pick a different target.
7. **Check STOP.** If stop condition met → write the FINAL REPORT and end.
   Otherwise go to step 2.

## SCORING

```bash
npm run build
# Convert with artifacts (layer-decision log for D4) :
./bin/html2pptx convert fixtures/pickles/index.html -o out.pptx --keep convert-artifacts
# Full-slide diff (D1) :
./bin/html2pptx diff fixtures/pickles/index.html out.pptx --keep diff-artifacts --threshold 0.01
# Aggregate the rubric (gates, D1 bands, Σ diff-ratio, pass_rate@0.5%) and
# regression-check every slide's band + Σ diff-ratio against the last accepted run :
node scripts/score-deck.mjs diff-artifacts/report.json convert-artifacts \
  --manual quality/manual-scores.json --baseline quality/last-accepted.json
```

`quality/manual-scores.json` carries the human-judged dims (D2/D3/D5) and gate
overrides; `quality/last-accepted.json` is the prior accepted scorecard (the
guard baseline — gitignored, regenerate with `--json` on every accept).

Compute, per `docs/quality-rubric.md`:
- **Hard gates G1–G4** (OOXML valid, text editable & not raster-only, no double
  text, clean+deterministic convert). Any FAIL ⇒ deck **Not shippable**.
- **Weighted score D1–D6 → 0–100**, `pass_rate@0.5%`, the **Σ diff-ratio** fine
  gradient (sum of per-slide diff ratios — the accept tiebreaker), and worst-5.

If `scripts/score-deck.mjs` does not exist yet, **build it first** (plan U1):
parse `report.json` for D1/`pass_rate`, parse the `convert --keep` layer log for
D4, run `validatePptxOutput` for G1, and emit the deck + per-slide scorecard.
D2/D3/D5 that need human eyes: inspect `diff-artifacts/slide-NN-*-diff.png` and
score the bands from the rubric.

## ACCEPT RULE (hard regression guard)

Accept the change **only if ALL hold** vs `LAST_ACCEPTED`:
- **No slide's D1 band dropped** (no regressions, even on already-poor slides).
- **Progress is shown:** either the band-based deck **score increased**, OR (when
  bands tie under the tightened cutoffs) the **Σ diff-ratio strictly decreased**.
  The tightened bands are coarse — a real fix can cut diff on many slides without
  crossing a cutoff — so a lower Σ diff-ratio with no band regression *is* genuine
  progress. A flat score **and** flat-or-worse Σ diff-ratio ⇒ revert.
- **All hard gates still PASS** that were passing before (never trade an editable
  text run or valid OOXML for diff pixels).
- `npm run typecheck && npm run test:unit` green.

Otherwise **revert**. The guard is non-negotiable — a change that improves one
slide by regressing another's band is rejected, and Σ diff-ratio may never be
gamed by rasterizing text or deleting content (G2/G3/D4 still bind).

## GUARDRAILS

- **Never game the rubric.** Do not delete/flatten editable text, rasterize text
  to win pixels, or special-case the fixture's exact strings. G2/G3/D4 exist to
  punish this; a reviewer will too.
- **One change per commit**, message states the target + measured delta
  (e.g. `fix(table): native matrix cell text — slide 25 7.53%→1.9%, score +4`).
- **Unit gate stays green.** Treat a red `test:unit` as an automatic revert.
- **Respect the layered architecture** (browser → compositor → pptx; text always
  native; z-order = spTree order). Don't introduce HTML into `<a:t>`.
- **Tag oracle-bound slides.** If a slide sits at a low non-zero diff with no
  visible defect in PowerPoint, mark it oracle-bound and stop spending iterations
  on it.
- **Periodically** (each phase boundary) open the deck in real PowerPoint and
  check AE1–AE6 — the LibreOffice oracle can't see everything.
- Work on a feature branch; commit as you go; do not force-push.

## STOP CONDITION (diminishing returns)

Stop when **either**:
1. **Target met:** all gates PASS **and** `pass_rate@0.5%` ≥ 25/27 **and**
   score ≥ 95/100; **or**
2. **Diminishing returns:** over the **last 3 accepted iterations**, total score
   gain **< 1.0 pt**, **no** hard gate still failing, and the remaining gap is
   dominated by **oracle-bound** slides.

Do not loop forever chasing sub-1% diffs on oracle-bound slides.

## COMMIT

For each accepted iteration:
```bash
git add <only the files you changed>
git commit -m "<type>(<area>): <target> — <slide/metric> <before>→<after>, score <Δ>"
```
Keep `LAST_ACCEPTED` and an append-only iteration log (target, delta, accept/revert).

## FINAL REPORT (on stop)

Emit:
- Final deck scorecard vs the 2026-06-18 baseline (gates, score, `pass_rate@1%`).
- Per-slide D1 before→after table.
- List of oracle-bound residuals (low diff, no PowerPoint defect).
- Any structural bets deferred (e.g. PowerPoint-native golden oracle, font
  embedding) with rationale.
- Confirmation the unit gate is green and every accepted change is committed.

---

### Quick reference — commands

| Purpose | Command |
|---------|---------|
| Build | `npm run build` |
| Unit gate | `npm run typecheck && npm run test:unit` |
| Convert (+layer log) | `./bin/html2pptx convert fixtures/pickles/index.html -o out.pptx --keep convert-artifacts` |
| Diff / D1 | `./bin/html2pptx diff fixtures/pickles/index.html out.pptx --keep diff-artifacts --threshold 0.01` |
| Score + guard | `node scripts/score-deck.mjs diff-artifacts/report.json convert-artifacts --manual quality/manual-scores.json --baseline quality/last-accepted.json` |
| Advance baseline (on accept) | `node scripts/score-deck.mjs diff-artifacts/report.json convert-artifacts --manual quality/manual-scores.json --json > quality/last-accepted.json` |
| Machine-readable diff | `diff-artifacts/report.json` (`slides[].diffPixelRatio`, `pass`, `passed`) |
