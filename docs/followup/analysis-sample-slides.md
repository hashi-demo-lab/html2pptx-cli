# sample deck — Slide-by-Slide Gap Analysis

**Fixture:** `fixtures/sample-deck/index.html`
**Slide count:** 27 (confirmed by `#count` and `SAMPLE_SLIDE_COUNT` in `src/browser/slide-nav.ts`)
**Plan:** `docs/plans/2026-06-18-001-feat-html-to-pptx-cli-plan.md`
**Component Catalog:** `docs/brainstorms/2026-06-18-html-to-pptx-cli-requirements.md` (slide indices there are off-by-one vs this fixture; table below uses actual slide numbers)

## Pipeline overview

| Path | Role |
|------|------|
| `src/compositor/component-discovery.ts` | Finds catalog roots on `.slide.current` |
| `src/compositor/component-registry.ts` | Maps class → mapper + strategy |
| `src/compositor/assemble.ts` | Components first, then `decompose.ts`, then text |
| `src/compositor/decompose.ts` | Generic visual layer walk (skips component subtrees) |
| `src/compositor/raster.ts` | Diff-gated PNG fallback |
| `src/compositor/native-mappers/*.ts` | Per-type native OOXML |
| `src/text/measure.ts` + `content-inject.ts` | Native text (AE6) |

**Critical gap:** `layout-grid.ts` and `timeline.ts` expect `spec.meta.cards`, `.nodes`, `.bars`, but `discoverComponents()` never populates meta (only tables get runs via `enrichComponentSpec` in `assemble.ts`). Grid/timeline/calc mappers therefore emit few or no native shapes and rely on **full-subtree raster** except timeline's default spine rect.

---

## Acceptance examples (AE1–AE6)

| AE | Slide # | `data-name` | Requirements | Primary code path |
|----|---------|-------------|--------------|-------------------|
| **AE1** | 1, 22 | Title, Thank You | R10, R11, R20 | `decompose.ts` → `linear-gradient.ts` / `raster.ts`; `content-inject.ts` (hero pillars `::before`) |
| **AE2** | 7 | Capability Framework | R15, R7 | `svg.ts` (radar raster + text exclusions); `decompose.ts` (pillar-list cards) |
| **AE3** | 18 | Timeline | R10, R16, R20 | `timeline.ts` (spine + nodes if meta; always `rasterizeSubtree` for stems/cards) |
| **AE4** | 21 | Business Value | R19, R5 | `layout-grid.ts` (`.calc`); `export-prep.ts` waits for calculator JS defaults |
| **AE5** | 25 | Maturity Matrix | R14, R7 | `table.ts` (`matrix-table`, `preferRasterFallback: true`) |
| **AE6** | All | — | R5, R6 | `text/measure.ts`, `browser/text-exclusion.ts`, `textbox.ts`, `table-text.ts` |

---

## Slide inventory (27 slides)

| # | `data-name` | Component type(s) | Known visual risks | Code owner file(s) |
|---|-------------|-------------------|--------------------|--------------------|
| 1 | Title | **Hero** — multi-layer radial+linear bg, grid overlay, `::after` dot mask, hero-mark gradient bar, hero-pillars + `::before` label | Radial/repeating gradients → raster; masked pseudo-elements; 92px display type metrics; pillar color bars (`hp i`) | `decompose.ts`, `raster.ts`, `native-mappers/linear-gradient.ts`, `text/content-inject.ts`, `text/measure.ts` |
| 2 | The Challenge | **Challenge tiles** (`.quad.quad-challenge`), **inline SVG** (`.tile-ic`×4), **takeaway** bar | Icons need hybrid raster; card `box-shadow`/`border-radius`; takeaway IBM-ink bar not in catalog | `component-registry` → `layout-grid.ts` (no meta → raster), `svg.ts`, generic `decompose.ts`/`rounded-rect.ts` |
| 3 | Executive Summary | **Score row**, **split-summary** (panel + callout verdict) | 5-tile row spacing; two-column grid; callout not catalogued; `overall-verdict` 36px hierarchy | `layout-grid.ts` (score-row, raster fallback), generic `decompose.ts` |
| 4 | Business Case | **Stat columns** (3-up) | Border-left bullets; `stat-big` blue headers; vertical centering | `layout-grid.ts` (stat-cols) |
| 5 | AI Readiness Impact | **Gap map** (6 rows), **tags** (pillar-coded pills in cells) | Arrow column (`→` text); two-cell grid; many individual `.tag` roots | `layout-grid.ts` (gap-map), `tags.ts` (per-tag native pills) |
| 6 | Findings | **Section divider** — hero bg, ghost `divider-num`, eyebrow | Same hero gradient risks as slide 1; large 62px display | `decompose.ts`, `raster.ts` |
| 7 | Capability Framework | **Radar SVG**, **pillar list**, legend swatches | Dashed polygon strokes/fill opacity (AE2); SVG `<text>` vs native overlay; pillar cards + shadows | `svg.ts`, generic `decompose.ts` (`.pillar-item` — **not in registry**) |
| 8 | Automation Workflows | **Findings/recs** — 2-col findings (`column-count:2`), horizontal rec cards, **takeaway** | CSS columns; rec-num circles (pillar color); dark takeaway bar | Generic `decompose.ts` (**no catalog entry**) |
| 9 | Quality Standards | Findings/recs + takeaway (pillar-quality rec-num purple) | Same as 8; pillar-specific rec-num color | Generic `decompose.ts` |
| 10 | Security & Compliance | Findings/recs + takeaway | Same as 8 | Generic `decompose.ts` |
| 11 | Lifecycle Management | Findings/recs + takeaway | Same as 8 | Generic `decompose.ts` |
| 12 | Operational Excellence | Findings/recs + takeaway | Same as 8 | Generic `decompose.ts` |
| 13 | Guardrail Readiness | **Guard grid** (2×2), status **tags** | Inner 2-col guard-cols; tag pills overlaid on cards | `layout-grid.ts` (guard-grid), `tags.ts` |
| 14 | Additional Scope | Findings/recs (engagement topics) | Same layout risks as 8–12 | Generic `decompose.ts` |
| 15 | Transformation | **Section divider** | Same as slide 6 | `decompose.ts`, `raster.ts` |
| 16 | Gap Inventory | **Data table** (compact), tags in cells | Dark header; row borders; tags inside cells (table + tag dual path) | `table.ts` (data-table), `tags.ts` |
| 17 | Gap Mapping | **Data table**, **phase-tag**, pillar tags | Phase mono styling; 4-column layout | `table.ts`, `tags.ts` |
| 18 | Timeline | **Timeline** — gradient spine, ticks, nodes, `::before` stems, 4 phase cards | Spine gradient (AE3); positioned nodes need `meta.nodes` (**missing**); connector stems pseudo-elements | `timeline.ts`, `raster.ts` |
| 19 | Business Benefits | **Benefit columns** (3-up) | Blue border-bottom headers; border-left bullets | `layout-grid.ts` (benefit-cols) |
| 20 | Module Authoring | **Before/after** comparison | `ba-col li::before` bullet dots; border-top accent (3px); ba-tag pills — **not in registry** | Generic `decompose.ts`, `raster.ts` |
| 21 | Business Value | **Calculator** — sliders, segmented bars, result tiles | Interactive UI → static snapshot (AE4); bar segment widths need `meta.bars` (**missing**); range input chrome | `layout-grid.ts` (calc), `export-prep.ts`, `tags.ts` (calc-tag) |
| 22 | Thank You | **Hero closing** — statement layout, `.mono` footer | Simpler hero bg than slide 1; centered statement | `decompose.ts`, `raster.ts` |
| 23 | Appendix | **Section divider** | Same as slide 6 | `decompose.ts`, `raster.ts` |
| 24 | Assessment Process | **Process flow** (4 steps + arrows) | Step cards; `process-arrow` `→` glyphs between steps | `layout-grid.ts` (process-flow) |
| 25 | Maturity Matrix | **Matrix table** — `mat-hit` highlight, score column | Dense 11–12px cells; blue highlight + outline (AE5); matrix prefers raster fallback | `table.ts` (matrix-table) |
| 26 | Roadmap Detail | **Roadmap grid** (4 phases), **outcome row** | Pillar `border-top` accents; outcome pills — **outcome-row not in registry** | `layout-grid.ts` (roadmap-grid), generic `decompose.ts` |
| 27 | Next Steps | **Next columns** (3-up), callout footer | Column headers uppercase blue; bottom callout bar | `layout-grid.ts` (next-cols), generic `decompose.ts` |

---

## Component category → risks → code path

| Category | Slides | Likely visual defects | Mapper / decompose path |
|----------|--------|----------------------|---------------------------|
| **Hero / title** | 1, 22 | Radial+repeating gradients, grid overlay, pseudo-element masks, gradient text-adjacent bars | Generic `decompose.ts`; `linear-gradient.ts` for mappable linear portions; `raster.ts` for complex; `content-inject.ts` for `Assessed across` |
| **Section divider** | 6, 15, 23 | Ghost oversized numbers, hero bg fidelity | Same as hero — `decompose.ts` + `raster.ts` |
| **Challenge tiles (quad)** | 2 | SVG icons, card elevation, vertical centering | Registry: `layout-quad` → `layout-grid.ts` (needs `meta.cards` or full raster); icons: `svg.ts` |
| **Score row** | 3 | 5 equal tiles, large score numerals | `layout-score-row` → `layout-grid.ts` |
| **Split summary** | 3 | Two-column panel + callout verdict box | **Uncatalogued** → `decompose.ts` per `.layer-01`, `.callout` |
| **Stat / benefit / next cols** | 4, 19, 27 | Border-left bullets, header accents, card shadows | `layout-stat-cols`, `layout-benefit-cols`, `layout-next-cols` → `layout-grid.ts` |
| **Gap map** | 5 | 3-column rows, arrow alignment, tag placement | `layout-gap-map` → `layout-grid.ts`; tags → `tags.ts` |
| **Radar chart** | 7 | Polygon opacity, dashed target stroke, label positioning | `radar-svg` → `svg.ts` (raster geometry, native SVG text via exclusions) |
| **Pillar list** | 7 | Score numerals, card shadows | **Uncatalogued** → `decompose.ts` on `.pillar-item` |
| **Findings / recs** | 8–12, 14 | CSS `column-count:2`, horizontal rec cards, colored rec-num circles, dark takeaway | **Uncatalogued** → `decompose.ts` on `.findings-recs`, `.takeaway` |
| **Guard grid** | 13 | 2×2 cards, inner 2-col detail, status tags | `layout-guard-grid` → `layout-grid.ts`; `tags.ts` |
| **Data tables** | 16, 17 | Header fill, cell borders, tags in cells | `data-table` → `table.ts` (structure from measured runs) |
| **Matrix table** | 25 | `mat-hit` highlight, score column, tiny type | `matrix-table` → `table.ts` (`preferRasterFallback`, hybrid raster) |
| **Timeline** | 18 | Gradient spine, tick marks, node rings, card stems (`::before`) | `timeline` → `timeline.ts` + mandatory `rasterizeSubtree` |
| **Before/after** | 20 | Border-top accent, pseudo bullet dots, summary footers | **Uncatalogued** → `decompose.ts` + `raster.ts` for `::before` dots |
| **Calculator** | 21 | Slider chrome, segmented bar widths/colors, result tiles at defaults | `calculator` → `layout-grid.ts`; `export-prep.ts` for JS settle; full raster if no `meta.bars` |
| **Process flow** | 24 | 4 step cards + arrow separators | `layout-process-flow` → `layout-grid.ts` |
| **Roadmap + outcomes** | 26 | Pillar top-border colors, outcome pills | `layout-roadmap` → `layout-grid.ts`; `.outcome-row` uncatalogued |
| **Tags / chips** | 5, 13, 16, 17, 21 | Pillar palette accuracy, pill radius, text on pill | `tag-pill`, `phase-tag`, `calc-tag` → `tags.ts` (native fill; text via U4) |

---

## Registry coverage gaps (Component Catalog vs code)

| Catalog component | In `component-registry.ts`? | Gap severity |
|-------------------|----------------------------|--------------|
| Hero / title / dividers | No (generic decompose) | **High** — AE1, R11 |
| Split summary panel | No | Medium |
| Pillar list | No | Medium — AE2 partial |
| Findings / recommendations | No | **High** — slides 8–12, 14 |
| Before/after | No | Medium — slide 20 |
| Outcome row | No | Low — slide 26 |
| Takeaway / callout bars | No | Medium — many slides |
| All grid/timeline/calc roots | Yes, but **meta enrichment missing** | **High** — native card/bar/node shapes never built |

---

## Recommended follow-up priorities

1. **Component meta enrichment** — populate `meta.cards`, `meta.nodes`, `meta.bars`, `meta.axisBounds` in discovery or a pre-mapper pass (mirrors table run enrichment).
2. **Catalog registry entries** for `findings-recs`, `before-after`, `split-summary`, `pillar-list`, `outcome-row`, `takeaway` — or accept raster with explicit AE6 text-exclusion selectors.
3. **AE1 hero slide** — validate per-layer decisions on slide 1; radial layers will raster (expected per KTD plan).
4. **AE5 matrix** — `structureFromTableRuns` does not read `mat-hit` class; highlighted cells may lose blue fill in native path (hybrid raster compensates).
5. **Align Component Catalog slide indices** to actual 27-slide fixture (catalog references slide 28 for Next Steps; fixture ends at slide 27).
