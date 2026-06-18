---
date: 2026-06-18
topic: html-to-pptx-cli
---

## Summary

A CLI that converts deck-shaped HTML to editable 16:9 PowerPoint. v1 is validated against the Pickles AI Readiness deck (27 slides, IBM Carbon styling, complex gradients and layouts). The converter supports all slide component types with higher fidelity than pptxgenjs. Text is always native and editable. Visual layers export as native OOXML when a per-layer visual diff confirms likeness to the browser reference; otherwise they fall back to high-resolution raster — text is never baked into images.

---

## Problem Frame

Teams author polished HTML slide decks (fixed 1280×720 stage, `.slide` sections) as a portable, web-renderable format. Delivery often requires PowerPoint — for client handoff, offline review, or corporate template workflows. Existing paths fall short:

- **pptxgenjs** cannot express CSS gradients, has weak shape fidelity, and produces layouts that diverge from browser-rendered HTML.
- **Screenshot-only export** preserves likeness but makes text uneditable.
- **Hybrid prototypes** (e.g. `export-pptx.mjs` in the Pickles project) prove text-over-background works but rasterize entire visual layers and depend on pptxgenjs limits.

The gap is a purpose-built HTML→PPTX CLI that treats the browser as the likeness reference, keeps all text editable, and composes slides from native primitives where possible — falling back to pixel-perfect raster only for layers that cannot match.

---

## Key Decisions

**Layered compositor over pure semantic mapping or flat screenshot.** The browser is the source of truth for layout and appearance. Each visual layer is decomposed, attempted as native OOXML, validated by visual diff, and rasterized only on mismatch. Text is always measured separately and placed as native PowerPoint text boxes or table cells on top.

**Text editability is non-negotiable.** No text content may be embedded solely in background images. This constraint drives the entire pipeline architecture and excludes whole-slide screenshot export.

**Pixel-perfect over forced-native.** When native OOXML mapping would visibly differ from the HTML (common for CSS radial positioning, masks, repeating gradients, pseudo-elements, multi-layer shadows), rasterize that layer — not the whole slide. Likeness beats claiming false native editability.

**Above pptxgenjs, not necessarily pure OOXML everywhere.** PowerPoint OOXML supports gradients and rich shapes that pptxgenjs does not expose. The CLI may use direct DrawingML generation or a lower-level library where pptxgenjs falls short. pptxgenjs is a reference for what to beat, not the implementation ceiling.

**Deck-convention input contract.** Input is HTML with a fixed `#stage` (1280×720) and `.slide` section elements — not arbitrary web pages. Slide boundaries are explicit in markup.

**Pickles deck as validation fixture.** The external reference deck exercises all component types and gradient complexity. Automated visual diff against browser renders is the quality gate.

**Static export for interactive slides.** Slides with JavaScript interactivity (e.g. calculator with range inputs) export at default state. No live controls in PPTX.

---

## Requirements

**Conversion core**

- R1. The CLI accepts a path to a local deck-shaped HTML file and writes a `.pptx` file to a specified output path.
- R2. Each `.slide` section in the input maps to exactly one 16:9 PowerPoint slide.
- R3. Slide dimensions are 13.333" × 7.5" (standard 16:9), matching the 1280×720 HTML stage aspect ratio.
- R4. The CLI processes all slides in document order without requiring manual per-slide configuration.

**Text editability**

- R5. Every visible text string in the HTML export renders as a native, editable PowerPoint text object (text box or table cell).
- R6. Text is never rendered only inside a raster background image. Raster layers must have text removed or made transparent before capture.
- R7. Exported text preserves approximate position, font family, size, weight, color, and alignment relative to the browser layout.
- R8. Uppercase CSS transforms (`text-transform: uppercase`) are applied to exported text content.

**Visual fidelity — component coverage**

- R9. The converter correctly renders all component types present in the Pickles validation deck (see Component Catalog below).
- R10. Linear gradients (single- and multi-stop, including IBM signature gradients) render with likeness indistinguishable from the browser reference under visual diff thresholds.
- R11. Radial and multi-layer hero backgrounds (cosmic gradients, grid overlays) render with pixel-level likeness.
- R12. Rounded cards (`border-radius` 8–16px) with solid fills and accent borders render correctly.
- R13. Box shadows render with acceptable likeness; native shadow where close, raster fallback where not.
- R14. Styled data tables (dark headers, cell borders, compact/matrix variants) export with editable cell text and correct visual styling.
- R15. SVG content (radar chart, stroke icons) renders with likeness matching the browser; native shape decomposition where feasible, raster fallback otherwise.
- R16. Timeline components (gradient spine, tick marks, circular nodes, connector stems) render correctly.
- R17. Layout grids (2/3/4-column cards, split panels, gap maps, process flows) preserve spatial relationships from the HTML.
- R18. Tag/chip components (pillar-coded colors, rounded pills) render with correct fill and text.
- R19. Calculator slide exports at default slider values with correct bar segment colors and editable numeric labels.
- R20. Decorative pseudo-element content (`::before`, `::after` stems, dots, swatches) renders correctly via raster or native equivalent.

**Native-first with diff-gated fallback**

- R21. For each decomposable visual layer, the pipeline attempts native OOXML export before raster fallback.
- R22. A per-layer visual diff compares the native export against a browser-rendered crop of that layer; raster fallback triggers on mismatch above configured threshold.
- R23. A full-slide visual diff runs on every exported slide against the browser reference as the final acceptance gate.

**Quality bar**

- R24. Output quality exceeds what pptxgenjs alone can produce on the Pickles deck — specifically for gradients, rounded shapes, table styling, and text positioning.
- R25. The CLI ships with an automated visual-diff harness usable in CI to validate exports against browser reference PNGs.

**Packaging**

- R26. v1 ships as a CLI with documented usage, exit codes for success/failure, and meaningful error messages when input does not match the deck convention.
- R27. v1 includes documentation covering input contract, component support, and validation workflow.

---

## Component Catalog

Reference inventory from the Pickles AI Readiness deck — all must be supported in v1.

| Component | Slides using it | Notes |
|---|---|---|
| Hero / title slides | 1, 22, 23 | Multi-layer radial + linear gradients, grid overlay, masked dot pattern |
| Section dividers | 6, 15, 24 | Large display type, numbered eyebrow, hero background |
| Challenge tiles (4-up grid) | 2 | SVG stroke icons, rounded cards, takeaway bar |
| Score row | 3 | 5 numeric tiles with labels |
| Split summary panel | 3 | Two-column findings + callout verdict |
| Stat columns (3-up) | 4 | Large stat headers, border-left bullets |
| Gap map rows | 5 | Two cells + arrow + pillar tags |
| Radar chart (SVG) | 7 | Polygons, dashed stroke, axis labels, legend swatches |
| Pillar list | 7 | Score + description cards |
| Findings / recommendations | 8–12, 14, 16 | Two-column panels, numbered rec circles, dark takeaway bar |
| Guard grid (2×2) | 13 | Status tags, two-column detail per card |
| Data tables | 17, 18, 26 | Styled headers, tags in cells, compact sizing |
| Timeline | 19 | Gradient spine, positioned nodes, connector stems, 4 phase cards |
| Benefit columns | 20 | Border-bottom headers, accent bullets |
| Before/after comparison | 21 | Border-top accent, bullet dots via pseudo-elements |
| Calculator | 22 | Segmented bars, range input chrome, computed stat boxes |
| Process flow | 25 | 4 steps with arrows |
| Roadmap grid | 27 | Border-top pillar colors, outcome row |
| Next steps (3-up) | 28 | Column headers, bullet lists, callout footer |

---

## Key Flows

- F1. **Standard conversion**
  - **Trigger:** User runs CLI with input HTML path and output PPTX path.
  - **Actors:** User, CLI, headless browser renderer.
  - **Steps:** Load HTML → enumerate `.slide` sections → for each slide: navigate browser to slide → decompose layers → attempt native export per layer with diff gating → measure and extract text → capture raster fallbacks → assemble PPTX slide with correct z-order → write file.
  - **Outcome:** Editable PPTX file with all slides converted.
  - **Covered by:** R1–R4, R5–R8, R21–R23.

- F2. **Visual diff validation**
  - **Trigger:** User runs validation command (or CI job) with reference HTML and exported PPTX.
  - **Actors:** User/CI, visual diff harness, headless browser, PPTX renderer.
  - **Steps:** Render browser reference PNGs per slide → render PPTX slides to PNGs → pixel-compare with configurable threshold → report per-slide pass/fail with diff images.
  - **Outcome:** Pass/fail report identifying slides that fail likeness acceptance.
  - **Covered by:** R22, R23, R25.

- F3. **Interactive slide static capture**
  - **Trigger:** Converter encounters a slide with JavaScript-driven content (calculator).
  - **Actors:** CLI, headless browser.
  - **Steps:** Load slide at default state without user interaction → wait for layout settle → proceed with standard decomposition.
  - **Outcome:** Static snapshot of interactive slide at default values; text labels remain editable.
  - **Covered by:** R19, static export decision.

---

## Acceptance Examples

- AE1. **Title slide hero gradient**
  - **Covers:** R10, R11, R20
  - **Given:** Pickles slide 1 (hero with multi-layer cosmic gradient and IBM grad progress mark)
  - **When:** CLI converts the deck and visual diff runs
  - **Then:** Full-slide diff passes; hero gradient likeness matches browser reference; title text ("AI Readiness Assessment"), client name, and pillar labels are selectable and editable in PowerPoint.

- AE2. **Radar chart slide**
  - **Covers:** R15, R7
  - **Given:** Pickles slide 7 (SVG radar + pillar list)
  - **When:** CLI converts the deck
  - **Then:** Radar chart visual matches browser reference; axis labels and pillar names/scores are editable text; chart polygons render with correct fill opacity and stroke styles.

- AE3. **Timeline slide**
  - **Covers:** R10, R16, R20
  - **Given:** Pickles slide 19 (gradient spine, nodes, connector stems, 4 phase cards)
  - **When:** CLI converts the deck
  - **Then:** Timeline spine gradient renders correctly; node circles and card content are visually correct; all phase titles, spans, and bullet text are editable.

- AE4. **Calculator slide at default state**
  - **Covers:** R19, R5
  - **Given:** Pickles slide 22 with all range inputs at HTML default values
  - **When:** CLI converts without user interaction
  - **Then:** Bar segments show correct colors and proportions for defaults; numeric output labels are editable text; no interactive controls in PPTX.

- AE5. **Maturity matrix table**
  - **Covers:** R14, R7
  - **Given:** Pickles slide 26 (wide matrix with highlighted cells and score column)
  - **When:** CLI converts the deck
  - **Then:** Table structure, header styling, and cell highlighting render correctly; all cell text is editable within PowerPoint table cells.

- AE6. **Text never in raster**
  - **Covers:** R5, R6
  - **Given:** Any slide in the Pickles deck
  - **When:** User selects all text in PowerPoint and attempts to edit
  - **Then:** Every text string is editable without ungrouping images or breaking background layers.

---

## Success Criteria

- All 27 Pickles slides pass full-slide automated visual diff against browser reference renders at the configured threshold.
- Every acceptance example (AE1–AE6) passes manual verification in PowerPoint.
- Side-by-side comparison with pptxgenjs-only export on the same deck shows visible quality improvement on gradient slides, rounded cards, and text positioning.
- CI can run the visual-diff harness and produce a pass/fail artifact without manual intervention.
- A recipient can open the exported PPTX and edit any text content without developer tooling.

---

## Scope Boundaries

**Deferred for later**

- Arbitrary HTML page conversion without the deck convention (auto-detecting slide boundaries).
- Interactive controls in PPTX (live calculator sliders, animations, slide transitions).
- URL/remote HTML input (v1 is local files only).
- HTML slide generation (upstream authoring pipeline).
- PowerPoint slide masters / corporate template injection.
- Batch conversion of multiple decks in one invocation.

**Outside this product's identity**

- A general-purpose HTML-to-PDF or HTML-to-image tool.
- A PowerPoint authoring UI or WYSIWYG editor.
- A replacement for browser-based slide presentation (the HTML deck remains the live presentation format).

---

## Dependencies / Assumptions

- A headless browser (Chromium-based) is available for layout measurement, reference rendering, and raster capture. The existing `export-pptx.mjs` prototype uses `agent-browser`; the CLI may use an equivalent.
- IBM Plex Sans and IBM Plex Mono fonts are available during browser render. Font metrics in exported text may require embedding or diff threshold tolerance.
- The Pickles validation deck lives at an external path (`pickles-ai-readiness/html/index.html`) and is copied or referenced for CI validation.
- PowerPoint OOXML supports native linear and radial gradient fills on shapes even though pptxgenjs does not — the CLI is not limited to pptxgenjs capabilities.
- CSS features with no PPTX equivalent (masks, repeating gradients, pseudo-elements) will always require raster fallback for those specific layers.
- Deck HTML does not rely on network resources at export time (fonts may be preconnected but should be cached or bundled).

---

## Sources / Research

- Pickles validation deck: `pickles-ai-readiness/html/index.html` — 27 slides, IBM Carbon design system, 8 distinct gradient usages, inline SVG charts and icons.
- Existing hybrid prototype: `pickles-ai-readiness/html/export-pptx.mjs` — layered text-over-background approach using agent-browser + pptxgenjs; proves the compositor model but is deck-specific and limited by pptxgenjs.
- pptxgenjs limitations: no native gradient fills on shapes (confirmed by maintainer, issue #1397); community recommends gradient images as workaround; insufficient for this product's quality bar.
- PowerPoint OOXML: native support for linear/radial gradient fills, rounded rectangles, tables, and grouped shapes — the gap is in mapping libraries, not the file format.

---

## Visualizations

```mermaid
flowchart TB
  HTML[Deck-shaped HTML] --> Browser[Headless browser render]
  Browser --> Decompose[Decompose slide into layers]
  Decompose --> Native{Native OOXML attempt}
  Native -->|diff passes| NativeLayer[Native shape / gradient / table]
  Native -->|diff fails| Raster[High-res raster capture]
  Browser --> TextMeasure[Measure text elements]
  TextMeasure --> HideText[Hide text in browser]
  HideText --> Raster
  NativeLayer --> Assemble[Assemble PPTX slide]
  Raster --> Assemble
  TextMeasure --> TextBoxes[Native editable text boxes]
  TextBoxes --> Assemble
  Assemble --> Diff[Full-slide visual diff]
  Diff -->|pass| PPTX[Editable PPTX output]
  Diff -->|fail| Report[Diff report with per-slide failures]
```
