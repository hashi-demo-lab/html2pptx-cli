# Text Fidelity Analysis — sample deck

**Date:** 2026-06-18
**Branch:** `feat/html-to-pptx-cli`
**Scope:** `src/text/*`, `src/compositor/assemble.ts`, `src/browser/text-exclusion.ts`
**Requirements:** R5–R8, R14, AE2, AE5, AE6

## Summary

Text measurement and native textbox export are wired end-to-end. Structural R6 compliance (text hidden before raster) is implemented via `text-exclusion.ts`. However, several gaps cause misaligned text, table cells exported as freestanding boxes, potential double text on SVG slides, and incomplete `::before` content injection beyond hero pillars.

---

## Top issues

### P0 — Table text may bypass native table cells

**Symptom:** Gap Inventory (16), Gap Mapping (17), Maturity Matrix (25) show 7.5–8% visual diff; cell text may appear as freestanding textboxes overlapping raster table chrome.

**Root cause:** `enrichComponentSpec` in `assemble.ts` only enriches TABLE specs with `meta.runs`. `table.ts` builds structure via `structureFromTableRuns`, which infers rows/cols from measured `<th>`/`<td>` bboxes. When inference fails or `preferRasterFallback` triggers (matrix), freestanding runs from `appendTextRuns` may duplicate or misposition relative to raster.

**Files:**
- `src/compositor/assemble.ts` — `enrichComponentSpec`, `runsWithinBounds`
- `src/compositor/native-mappers/table.ts` — `structureFromTableRuns`, `mapTable`
- `src/text/table-text.ts` — `partitionTableRuns`, `isTableCellRun`

**Fix approach:**
1. Strengthen table run grouping (row/col clustering tolerance).
2. Suppress freestanding textboxes for runs already mapped to table cells.
3. Parse `mat-hit` → `highlighted` without losing editable cell text.

### P0 — Component subtree text not excluded before component raster

**Symptom:** Tags inside table cells, rec-num circles, calculator labels may appear in raster captures AND as native text (double text, AE2/AE6 violation).

**Root cause:** `applyComponentTextExclusions` hides text inside component selectors, but individual `.tag` roots inside tables are separate discovered components. SVG raster (`svg.ts` `rasterizeSubtree: true`) relies on text exclusion of SVG `<text>` nodes — measured separately as native overlays.

**Files:**
- `src/compositor/assemble.ts` — `applyComponentTextExclusions`
- `src/browser/text-exclusion.ts` — `applyTextExclusion`
- `src/compositor/native-mappers/svg.ts`

**Fix approach:**
1. Ensure SVG `<text>` measured runs are excluded before radar raster capture.
2. Extend exclusion to all measured runs within component bounds before `rasterizeSubtree`.
3. Add integration test asserting no duplicate text centroids on slide 7.

### P0 — `content-inject.ts` covers only hero pillars

**Symptom:** CSS `content:` text from `::before`/`::after` (timeline stems, ba-col bullet dots, rec-num labels) is invisible to `measureSlideText` unless rasterized.

**Root cause:** KTD7 injector only handles `.hero-pillars::before` ("Assessed across"). Other sample-deck patterns fall through to decorative raster without editable text equivalent.

**Files:**
- `src/text/content-inject.ts` — `injectKnownContent`
- `src/compositor/decompose.ts` — pseudo-element layers

**Fix approach:**
1. Add injectors for timeline phase labels, `rec-num` content, `ba-col li::before` dots (or accept raster-only with verified R6).
2. Call `injectKnownContent` before `measureSlideText` in pipeline (already in `export-prep.ts` / pipeline).

### P1 — Text position drift vs browser

**Symptom:** 2–4% diff on text-heavy slides; uppercase headers and large display type (92px title) may shift vertically.

**Root cause:** `getBoundingClientRect` bboxes mapped 1:1 to `a:off`/`a:ext` without line-height or padding compensation. PowerPoint default internal margins on txBox differ from CSS.

**Files:**
- `src/text/measure.ts` — `measureElement`
- `src/text/textbox.ts` — `textRunToOptions`, `appendTextRuns`
- `src/pptx/sp-tree.ts` — `appendTextBox` bodyPr margins

**Fix approach:**
1. Zero out `a:bodyPr` inset on measured boxes.
2. Apply `autofit` none with explicit extents matching browser bbox.
3. Calibrate on slide 1 title and slide 3 `overall-verdict`.

### P1 — Uppercase transform (R8) incomplete coverage

**Symptom:** Column headers (`text-transform: uppercase`) may export as mixed case if transform not captured.

**Root cause:** `formatTextRunContent` applies uppercase when `run.transform === 'uppercase'`, but nested spans or inherited transforms may not propagate to leaf measurement.

**Files:**
- `src/text/measure.ts` — captures `cs.textTransform` per element
- `src/text/textbox.ts` — `formatTextRunContent`

**Fix approach:**
1. Walk computed style including inherited `text-transform`.
2. Add unit test for `.next-cols h3` uppercase on slide 27.

### P1 — `column-count:2` findings text measurement

**Symptom:** Findings bullets on slides 8–12 may measure as single wide boxes or fragment incorrectly.

**Root cause:** `measureSlideText` treats leaf elements with direct text; CSS columns reflow text into non-DOM column boxes.

**Files:**
- `src/text/measure.ts`

**Fix approach:**
1. Measure individual `<li>` elements within `.findings-recs`.
2. Or add dedicated findings-recs mapper with per-item bounds.

### P2 — Font family fallback

**Symptom:** IBM Plex Sans/Mono may fall back to Calibri in PowerPoint if not embedded.

**Root cause:** OOXML references font name but template may not embed Plex files.

**Files:**
- `src/pptx/template.ts`
- `src/text/textbox.ts` — font family not yet mapped from `cs.fontFamily`

**Fix approach:**
1. Map `fontFamily` from measured runs to `a:rPr@typeface`.
2. Document font installation requirement for fidelity.

### P2 — Calculator `<output>` elements

**Symptom:** AE4 numeric labels should be editable at default slider values.

**Root cause:** `measure.ts` includes `<output>` as leaf text; calculator JS must settle before measure (`export-prep.ts`).

**Files:**
- `src/browser/export-prep.ts`
- `src/text/measure.ts`

**Fix approach:**
1. Verify `waitForCalculatorDefaults` completes before measure on slide 21.
2. Assert output values match fixture defaults in integration test.

---

## Requirement traceability

| Req | Status | Gap |
|-----|--------|-----|
| R5 | Partial | `::before` content beyond hero pillars not injected |
| R6 | Structural OK | Risk on SVG + component raster overlap |
| R7 | Partial | txBox margin/position drift on large type |
| R8 | Partial | Inherited uppercase may miss |
| R14 | Partial | Table cell text vs freestanding duplication |
| AE2 | At risk | Radar labels + raster double text |
| AE5 | At risk | Matrix cell text positioning |
| AE6 | Manual verify | No automated OCR detector (deferred per plan) |

---

## Fix priority order

1. Table run partitioning + suppress duplicate freestanding cell text
2. SVG/component raster text exclusion before capture
3. Expand `content-inject.ts` for known sample-deck `::before` patterns
4. txBox bodyPr zero-inset calibration
5. Font family mapping from computed styles
