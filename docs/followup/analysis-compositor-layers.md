# Compositor / Visual Layer Analysis — Pickles Deck

**Date:** 2026-06-18
**Branch:** `feat/html-to-pptx-cli`
**Scope:** `decompose.ts`, `assemble.ts`, `component-registry.ts`, `native-mappers/*`, `raster.ts`, `per-layer.ts`
**Requirements:** R9–R13, R20, R21–R22, AE1, AE3

## Summary

The layered compositor pipeline is wired: component discovery → native mappers → generic decompose → per-layer diff gating → raster fallback → text append. Post NoNamespace fix, PPTX opens cleanly. Visual quality gaps stem from incomplete meta enrichment, uncatalogued component types, aggressive raster fallback, and native mapper stubs that emit minimal shapes before delegating to raster.

---

## Top issues

### P0 — Component meta never populated (cards, nodes, bars)

**Symptom:** Layout grids, timeline, and calculator emit empty or minimal native shapes then rasterize entire subtrees.

**Root cause:** `discoverComponents()` returns bounds/classes only. `enrichComponentSpec()` enriches tables with `meta.runs` but not `meta.cards`, `meta.nodes`, `meta.bars`. Mappers in `layout-grid.ts` and `timeline.ts` read empty meta arrays and set `rasterizeSubtree: true`.

**Files:**
- `src/compositor/component-discovery.ts`
- `src/compositor/assemble.ts` — `enrichComponentSpec`
- `src/compositor/native-mappers/layout-grid.ts` — `getGridCards`, `getCalcBars`
- `src/compositor/native-mappers/timeline.ts` — `getTimelineNodes`

**Fix:** Browser-side evaluate pass measuring child card/node/bar bounds into `spec.meta` before `mapComponent`.

### P0 — Uncatalogued component types fall through generic decompose

**Symptom:** Findings/recs (slides 8–12, 14), pillar list (7), before/after (20), split-summary (3), takeaway bars — highest diff on slide 9 (8.9%).

**Root cause:** `COMPONENT_ROOT_SELECTORS` and `component-registry.ts` lack entries for `.findings-recs`, `.pillar-item`, `.before-after`, `.split-summary`, `.takeaway`, `.outcome-row`.

**Files:**
- `src/compositor/component-discovery.ts` — `COMPONENT_ROOT_SELECTORS`
- `src/compositor/component-registry.ts`
- `src/compositor/decompose.ts` — generic layer walk

**Fix:** Register catalog components OR add composite selectors with dedicated mappers / explicit raster+exclusion strategy.

### P0 — Matrix table prefers raster but native path loses highlights

**Symptom:** Maturity Matrix (25) 7.5% diff; `mat-hit` blue cells may not match browser.

**Root cause:** `table.ts` sets `rasterizeSubtree: isMatrix` and `structureFromTableRuns` does not inspect `mat-hit` class for `highlighted` flag.

**Files:**
- `src/compositor/native-mappers/table.ts` — `structureFromTableRuns`, `cellFill`

**Fix:** Map `mat-hit` → `highlighted: true` in table structure builder.

### P1 — Hero multi-layer backgrounds (AE1)

**Symptom:** Title slide 3.7% diff; radial + repeating-linear + grid overlay + `::after` dot mask.

**Root cause:** `decompose.ts` emits separate layers per stacking context. `linear-gradient.ts` handles mappable linear gradients; radial/repeating fall to raster per KTD plan. Per-layer diff may reject acceptable native fragments (KTD13 calibration needed).

**Files:**
- `src/compositor/decompose.ts`
- `src/compositor/native-mappers/linear-gradient.ts`
- `src/compositor/raster.ts`
- `src/diff/per-layer.ts`

**Fix:** Tune per-layer `maxDiffPixelRatio` for hero layers; validate z-order assembly.

### P1 — Pseudo-element decorations (R20)

**Symptom:** Timeline stems (`::before`), hero dot masks (`::after`), ba-col bullet dots missing or wrong.

**Root cause:** `decompose.ts` reads `::before`/`::after` computed styles and emits pseudo-tagged layers. Complex positioned pseudo-elements may clip incorrectly or rasterize without text exclusion.

**Files:**
- `src/compositor/decompose.ts` — `emitLayer` with pseudo param
- `src/compositor/raster.ts`

**Fix:** Verify pseudo layers merge into parent bounds; ensure text exclusion runs before pseudo raster captures.

### P1 — Box shadows and border-radius (R12, R13)

**Symptom:** Card elevation on challenge tiles, pillar cards, guard grid appears flat or differs from browser.

**Root cause:** `tryRoundedRectMapper` handles solid fills + radius; `applyOuterShadow` in `assemble.ts` applies after native build. Shadow likeness may fail per-layer diff → unnecessary raster.

**Files:**
- `src/compositor/native-mappers/rounded-rect.ts`
- `src/compositor/native-mappers/shadow.ts`
- `src/compositor/assemble.ts` — `tryBuildNativeFragment`

**Fix:** Calibrate shadow on slides 2, 7, 13; accept native shadow when within KTD13 tolerance.

### P1 — SVG hybrid path (AE2)

**Symptom:** Radar chart 2.1% diff; dashed target polygon, fill opacity.

**Root cause:** `svg.ts` always `rasterizeSubtree: true` for geometry; SVG `<text>` extracted as native overlays. Raster scale or clip may not match browser anti-aliasing.

**Files:**
- `src/compositor/native-mappers/svg.ts`
- `src/compositor/raster.ts` — `RASTER_CAPTURE_SCALE = 2`

**Fix:** Verify text exclusion on SVG subtree; tune adaptive raster for icon-only `.tile-ic` clips.

### P2 — Per-layer diff gating too strict or too loose

**Symptom:** Unnecessary raster bloat (4.7 MB output) OR native layers that visibly wrong pass gate.

**Root cause:** Single threshold profile may not suit both simple gradient cards and complex hero layers (KTD13 recommends separate profiles).

**Files:**
- `src/diff/per-layer.ts`
- `src/compositor/assemble.ts` — `diffNativeFragment` call

**Fix:** Implement per-`typeHint` threshold overrides; calibrate on slides 2, 12 before slide 1.

### P2 — Z-order and monotonic shape IDs (KTD9)

**Symptom:** Rare overlap inversion on dense slides.

**Root cause:** Component shapes appended before decomposed layers; z-index sort in decompose may not align with component bounds overlap.

**Files:**
- `src/compositor/assemble.ts` — assembly order
- `src/pptx/sp-tree.ts` — ID allocator

**Fix:** Audit z-order on slide 7 (radar over pillar cards).

---

## Native vs raster decision matrix

| Layer type | Native attempt | Typical outcome | Notes |
|------------|---------------|-----------------|-------|
| Linear gradient | Yes | Native or raster via diff | IBM signature gradients |
| Radial gradient | Attempted | Raster | Expected per KTD |
| Solid rounded rect | Yes | Native + shadow | Cards, tags |
| Box shadow only | Via native shape | Native or raster | KTD13 tolerance |
| Pseudo `::before/::after` | Decompose emit | Raster common | R20 |
| Layout grid cards | Yes (if meta) | **Raster** (meta empty) | P0 gap |
| Timeline spine/nodes | Partial | Raster subtree always | `rasterizeSubtree: true` |
| SVG radar/icons | Geometry raster | Raster + native text | AE2 hybrid |
| Data/matrix table | Yes | Native structure + raster matrix | mat-hit gap |
| Tags/pills | Yes | Native roundRect fill | Text via U4 |

---

## Recommended fix sequence

1. Implement `enrichComponentMeta()` for cards, nodes, bars (unblocks grid/timeline/calc native paths)
2. Register or raster-strategy for findings-recs, pillar-list, before-after, takeaway
3. Fix `mat-hit` highlighting in `table.ts`
4. Calibrate per-layer diff thresholds (KTD13)
5. Expand pseudo-element raster quality and text exclusion
