---
title: "feat: HTML-to-PPTX CLI with layered compositor"
type: feat
status: completed
date: 2026-06-18
deepened: 2026-06-18
origin: docs/brainstorms/2026-06-18-html-to-pptx-cli-requirements.md
---

# feat: HTML-to-PPTX CLI with layered compositor

## Summary

Bootstrap a Node.js/TypeScript CLI that converts deck-shaped HTML (`#stage` 1280×720, `.slide` sections) into editable 16:9 PowerPoint using a layered compositor: Playwright for browser reference renders, OpenXmlSdkTs for native DrawingML layers with diff-gated raster fallback, and a LibreOffice-based visual-diff harness validated against a vendored sample-deck fixture.

---

## Problem Frame

Teams author polished HTML slide decks as a portable, web-renderable format. Delivery often requires PowerPoint for client handoff, offline review, or corporate workflows. Existing paths fall short: pptxgenjs cannot express CSS gradients and weak shape fidelity; screenshot-only export preserves likeness but makes text uneditable; the sample deck's `export-pptx.mjs` prototype proves text-over-background works but rasterizes entire visual layers.

This plan implements the purpose-built CLI described in the origin brainstorm (see origin: `docs/brainstorms/2026-06-18-html-to-pptx-cli-requirements.md`): browser as likeness reference, all text native and editable, native OOXML per visual layer with diff-gated raster fallback, validated against all 27 sample-deck slides.

---

## Requirements

Requirements trace to the origin document. Grouped by concern; R-IDs are continuous.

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

- R9. The converter correctly renders all component types present in the sample-deck validation deck (see origin Component Catalog).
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
- R23. A full-slide visual diff runs on every slide in an export against the browser reference as the final acceptance gate (invoked via `diff` subcommand, `convert --check`, or CI — not on every bare `convert`).

**Quality bar**

- R24. Output quality exceeds what pptxgenjs alone can produce on the sample deck — specifically for gradients, rounded shapes, table styling, and text positioning.
- R25. The CLI ships with an automated visual-diff harness usable in CI to validate exports against browser reference PNGs.

**Packaging**

- R26. v1 ships as a CLI with documented usage, exit codes for success/failure, and meaningful error messages when input does not match the deck convention.
- R27. v1 includes documentation covering input contract, component support, and validation workflow.

---

## Key Flows

Traceability for F-IDs cited in implementation units. Carried from origin.

- **F1. Standard conversion** — Trigger: `html2pptx convert <input> -o <output>`. Steps: validate deck contract → load HTML in Playwright → for each `.slide`: navigate, decompose layers, native export with per-layer diff gating, measure text, raster fallbacks, assemble slide → write `.pptx`. Outcome: editable PPTX. Covered by: R1–R8, R21–R22. Units: U2, U4, U5, U6, U8.
- **F2. Visual diff validation** — Trigger: `html2pptx diff <html> <pptx>` or `convert --check`. Steps: browser reference PNGs per slide → PPTX→PNG renders → pixelmatch with thresholds → per-slide pass/fail report. Outcome: validation artifact. Covered by: R22, R23, R25. Units: U3.5, U7; wired from U8 via `--check`.
- **F3. Interactive slide static capture** — Trigger: converter encounters JS-driven slide (calculator). Steps: load at default state, wait for layout settle, proceed with F1. Outcome: static snapshot; labels remain editable. Covered by: R19. Units: U2 (`export-prep.ts`).

---

## Key Technical Decisions

**KTD1. OpenXmlSdkTs as the compositor core, not pptxgenjs.** pptxgenjs cannot express shape gradients (see origin research). PowerPoint OOXML natively supports linear/radial gradient fills; OpenXmlSdkTs (Eric White, 2026) provides typed DrawingML XML manipulation in TypeScript. pptxgenjs remains a quality floor to beat, not an implementation dependency.

**KTD2. Playwright Chromium for browser reference and capture.** Fixed `viewport: {1280, 720}`, `document.fonts.ready` for settle, CSS injection to disable animations and hide deck chrome. Port measurement patterns from the sample-deck prototype (`export-pptx.mjs`) but replace `agent-browser` CLI subprocess calls with programmatic Playwright for CI determinism.

**KTD3. Template-seeded PPTX, not from-scratch OOXML.** Ship a minimal blank 16:9 `.pptx` template (presentation + slide master + layout + theme). Clone per run and append slide parts via OpenXmlSdkTs. Generating master/layout/theme programmatically is high-risk with little v1 benefit.

**KTD4. LibreOffice → PDF → Ghostscript for PPTX→PNG in CI.** LibreOffice `--convert-to png` exports only slide 1; the production path is `soffice --headless --convert-to pdf` then `gs -sDEVICE=pngalpha -r96` (~1280×720). Pin LibreOffice and font packages in CI Docker image. Evaluate `node-pptx-png` in parallel as a lighter alternative; adopt only if gradient/rounded-rect fidelity holds on a 10-slide golden set.

**KTD5. Per-layer diff uses browser crop vs native fragment rendered through the same PPTX pipeline.** Native-only layers are assembled into a throwaway single-layer slide, rendered via the PPTX→PNG pipeline, and compared to the browser crop. This avoids apples-to-oranges comparison between DrawingML and Chromium pixels.

**KTD6. Layer decomposition by stacking context and positioned elements.** Walk the DOM within each `.slide`, group visual primitives by stacking context boundaries. Pseudo-element decorations merge into their originating element's layer. Text nodes are excluded from visual layers and handled separately (R5, R6).

**KTD7. CSS `content:` text handled via pre-export DOM injection.** Generated strings (e.g. hero pillar labels from `::before`) are not DOM nodes. Inject equivalent `<span>` elements with matching computed positions before text measurement so R5 holds. Known sample-deck patterns get explicit injectors; unknown `content:` text falls back to decorative raster with a warning.

**KTD8. Vendored sample-deck fixture with offline fonts.** Copy `sample-deck-source/index.html` and assets into `fixtures/sample-deck/`. Bundle IBM Plex Sans/Mono as local `@font-face` overrides so export runs without network (origin assumption). CI never depends on external checkout.

**KTD9. Z-order = `p:spTree` document order.** First child is backmost. Append visual layers sorted by CSS z-index ascending, then append all text boxes last. Monotonic `cNvPr@id` per slide.

**KTD10. Diff thresholds as two knobs.** `pixelmatch` `threshold` (per-pixel color tolerance, start 0.1) and `maxDiffPixelRatio` (fraction of differing pixels). Full-slide gate starts at 0.01; per-layer crops use looser ratios (see KTD13). Cross-renderer HTML↔LibreOffice diffs will not be pixel-identical; thresholds gate regressions, not perfection.

**KTD11. Slide activation via hash navigation.** Match prototype: `file://<path>#/${n}` + wait for `.slide.current`. Inject export CSS to hide `#progress`, `#counter`, `#help` inside `#stage`.

**KTD12. Exit code contract.** `0` success; `1` input contract violation; `2` browser/runtime unavailable; `3` conversion error; `4` diff failure (PPTX written, report emitted). `--check` on convert runs full-slide diff and exits `4` on failure.

**KTD13. Separate diff threshold profiles for per-layer vs full-slide gates.** Per-layer diff rejects visibly wrong native attempts (looser gate: e.g. `maxDiffPixelRatio` 0.08–0.15 on simple gradient cards) because Chromium crops compared to LibreOffice-rendered native fragments will not be pixel-identical. Full-slide acceptance stays tighter (e.g. 0.01). Calibrate on slides 2 and 12 before hero slide 1 work. Purpose is to avoid unnecessary raster bloat when native layers are already acceptable in PowerPoint.

**KTD14. Shared text-exclusion contract before raster capture.** `src/browser/text-exclusion.ts` applies `visibility:hidden` (not `display:none`) to all measured text nodes and KTD7-injected spans before any layer raster capture. U5 `raster.ts` must call this module; measurement runs before exclusion.

---

## High-Level Technical Design

### Pipeline topology

```mermaid
flowchart TB
  CLI[html2pptx CLI] --> Validate[Validate deck contract]
  Validate --> Browser[Playwright: load + prep export env]
  Browser --> Loop{For each .slide}
  Loop --> Decompose[Decompose visual layers]
  Decompose --> PerLayer{Per layer}
  PerLayer --> Native[Build native OOXML fragment]
  Native --> LayerDiff[Per-layer diff vs browser crop]
  LayerDiff -->|pass| KeepNative[Append native to spTree]
  LayerDiff -->|fail| Raster[Capture raster PNG text-hidden]
  Raster --> AppendPic[Append p:pic to spTree]
  PerLayer --> Text[Measure text runs]
  Text --> AppendText[Append native text boxes last]
  AppendText --> Loop
  Loop --> Write[Write .pptx]
  Write --> FullDiff[Full-slide visual diff]
  FullDiff --> Report[Pass/fail report + artifacts]
```

### Coordinate mapping

| HTML stage | PPTX slide |
|---|---|
| 1280 × 720 px | 13.333" × 7.5" (12,192,000 × 6,858,000 EMU) |
| CSS px position | `a:off` / `a:ext` via linear scale |
| CSS `font-size` px | `a:rPr@sz` hundredths of point (px × 0.75 × 100) |
| CSS `linear-gradient` angle | `a:lin@ang` (1/60,000 deg, CCW from +X) |
| CSS `border-radius` | `a:prstGeom prst="roundRect"` + `adj` guide |

High-res raster fallback captures use `deviceScaleFactor: 2` (2560×1440) mapped to the same EMU bounds.

### Phased delivery

| Phase | Units | Outcome |
|---|---|---|
| Foundation | U1–U3, U3.5 | CLI skeleton, browser runtime, OOXML compositor, PPTX→PNG renderer |
| Text + core compositor | U4–U5 | Editable text, linear gradients, rounded rects, diff-gated raster |
| Component coverage | U6 | All sample-deck component types |
| Quality gate | U7–U8 | Full-slide diff CI, docs, exit codes |

---

## Scope Boundaries

**In scope (v1)**

- Full origin brainstorm requirements R1–R27
- sample deck as validation fixture (27 slides)
- `convert` and `diff` subcommands
- Local file input only

**Deferred for later** (from origin — carried verbatim)

- Arbitrary HTML page conversion without the deck convention (auto-detecting slide boundaries).
- Interactive controls in PPTX (live calculator sliders, animations, slide transitions).
- URL/remote HTML input (v1 is local files only).
- HTML slide generation (upstream authoring pipeline).
- PowerPoint slide masters / corporate template injection.
- Batch conversion of multiple decks in one invocation.

**Outside this product's identity** (from origin — carried verbatim)

- A general-purpose HTML-to-PDF or HTML-to-image tool.
- A PowerPoint authoring UI or WYSIWYG editor.
- A replacement for browser-based slide presentation (the HTML deck remains the live presentation format).

### Deferred to Follow-Up Work

- Automated AE6 text-in-raster detector (OCR sampling under text bounds); v1 relies on manual PowerPoint verification plus structural guarantee (R6 workflow).
- `node-pptx-png` adoption if LibreOffice spike succeeds but Node renderer proves equivalent on full 27-slide suite.
- pptxgenjs baseline comparison automation for success criteria side-by-side; v1 documents manual comparison procedure.
- Slide debug mode (`--slide N` single-slide export) — useful but not blocking v1 ship.

---

## System-Wide Impact

**End users** receive editable PPTX files openable in PowerPoint without developer tooling.

**Developers** need Node.js 18+, Playwright Chromium, and LibreOffice + Ghostscript for full validation. CI runs in a pinned Docker image with bundled fonts.

**Downstream consumers** of the sample-deck project can replace `export-pptx.mjs` with this CLI once parity is proven.

---

## Risks and Dependencies

| Risk | Mitigation |
|---|---|
| LibreOffice render ≠ Chromium render | Tune diff thresholds; per-layer gate uses same renderer for native fragments; document expected cross-renderer tolerance |
| Radial CSS gradients fail native mapping | Expect raster fallback (origin decision); native attempt still runs for R21 compliance |
| Font metric drift (IBM Plex) | Bundle fonts in fixture; `document.fonts.ready`; widen text-adjacent diff tolerance |
| OpenXmlSdkTs is new (v1.0.x) | Template-seed approach limits API surface; spike early in U3 |
| Layer decomposition complexity on hero slides | Worked example in U5 test scenarios (slide 1); iterate decomposition rules |
| Per-layer false-fail → raster bloat | KTD13 looser per-layer thresholds; calibrate on slides 2 and 12 before hero work |
| Broken OPC package (duplicate r:id / missing override) | U3 relationship allocator tests; 3-slide + 2-image integration test |
| Temp disk usage (27 slides × layers × 2× PNG) | `--keep` for debugging; auto-cleanup on success; document footprint |

**Dependencies:** Playwright, OpenXmlSdkTs, sharp, pixelmatch, pngjs; LibreOffice + Ghostscript (CI/system); vendored sample-deck fixture and IBM Plex font files.

### Dependencies and Assumptions

Carried from origin for implementer onboarding:

- Headless Chromium (Playwright) is available for layout measurement, reference rendering, and raster capture.
- IBM Plex Sans and IBM Plex Mono are bundled offline in the vendored fixture; font metrics may require diff threshold tolerance.
- PowerPoint OOXML supports native linear and radial gradient fills on shapes; the gap is mapping libraries, not the file format.
- CSS features with no PPTX equivalent (masks, repeating gradients, pseudo-elements, multi-layer shadows) require raster fallback for those layers.
- Deck HTML must not rely on network resources at export time.
- sample-deck validation deck is vendored in-repo at `fixtures/sample-deck/` for CI.

---

## Acceptance Examples

Carried from origin for verification traceability.

- AE1. **Title slide hero gradient** — Covers R10, R11, R20. sample-deck slide 1: full-slide diff passes; title, client name, pillar labels editable.
- AE2. **Radar chart slide** — Covers R15, R7. sample-deck slide 7: chart visual matches; axis labels and pillar names/scores editable; no double text.
- AE3. **Timeline slide** — Covers R10, R16, R20. sample-deck slide 19: spine gradient correct; phase titles and bullets editable.
- AE4. **Calculator slide at default state** — Covers R19, R5. sample-deck slide 22: bar segments correct for defaults; numeric labels editable; no interactive controls.
- AE5. **Maturity matrix table** — Covers R14, R7. sample-deck slide 26: table structure and highlighting correct; all cell text editable.
- AE6. **Text never in raster** — Covers R5, R6. Any sample-deck slide: every text string editable without ungrouping images.

---

## Success Criteria

Carried from origin for end-to-end verification traceability.

- All sample-deck slides (canonical count resolved during U2 vendoring) pass full-slide automated visual diff at configured threshold.
- Every acceptance example (AE1–AE6) passes manual verification in PowerPoint.
- Side-by-side comparison with pptxgenjs-only export shows visible quality improvement on gradients, rounded cards, and text positioning (R24; manual procedure in v1).
- CI runs the visual-diff harness and produces a pass/fail artifact without manual intervention.
- Recipients can open exported PPTX and edit any text without developer tooling.

---

## Implementation Units

### U1. Project scaffolding and PPTX template seed

**Goal:** Establish the Node.js/TypeScript project skeleton, CLI entrypoint, blank 16:9 PPTX template, and repo conventions.

**Requirements:** R26 (partial), R3

**Dependencies:** None

**Files:**
- `package.json`
- `tsconfig.json`
- `src/cli.ts`
- `src/index.ts`
- `bin/html2pptx`
- `templates/blank-16x9.pptx`
- `README.md` (stub)
- `AGENTS.md`
- `.gitignore`
- `vitest.config.ts`

**Approach:** ESM TypeScript project. CLI framework: `commander` with `convert` and `diff` subcommand stubs. Generate `templates/blank-16x9.pptx` once (minimal presentation, one blank layout, 16:9 `p:sldSz`). Vitest for unit tests. `bin/html2pptx` points to compiled `dist/cli.js`.

**Patterns to follow:** Standard Node CLI packaging (`"bin"`, `"type": "module"`, `exports` field).

**Test scenarios:**
- Happy path: `html2pptx --help` prints usage with `convert` and `diff` subcommands.
- Happy path: `html2pptx convert --help` shows `--output`, `--check`, `--keep` flags.
- Edge case: invoking with no subcommand prints help and exits non-zero.

**Verification:** `npm run build` succeeds; `html2pptx --help` runs; template opens in PowerPoint/LibreOffice without repair prompt.

---

### U2. Playwright browser runtime and export environment

**Goal:** Headless Chromium integration with deterministic export prep: viewport lock, font loading, animation disable, deck chrome hiding, slide navigation.

**Requirements:** R1 (partial), R4, F1, F3

**Dependencies:** U1

**Files:**
- `fixtures/sample-deck/` (vendored HTML, assets, offline IBM Plex `@font-face` overrides)
- `src/browser/context.ts`
- `src/browser/slide-nav.ts`
- `src/browser/export-prep.ts`
- `src/browser/capture.ts`
- `src/coords.ts`
- `test/browser/export-prep.test.ts`
- `test/coords.test.ts`

**Approach:** Vendor sample deck into `fixtures/sample-deck/` with offline fonts (resolve canonical slide count during vendoring; align Component Catalog index with `data-name` attributes). Load HTML via `pathToFileURL` resolved relative to input directory; fail fast on broken asset refs. `BrowserSession` class wrapping Playwright `chromium.launch` with CI stability args (`--disable-gpu`, `--force-color-profile=srgb`). Context: `viewport: {1280, 720}`, `deviceScaleFactor: 1`. `export-prep.ts` injects CSS: disable animations/transitions, hide `#progress`, `#counter`, `#help`, wait for calculator default state on F3 slides. `slide-nav.ts` opens `file://` URL with `#/${n}`, waits for `.slide.current`. `capture.ts` provides `screenshotStage()`, `screenshotClip(bounds, {scale})`, `hideElements(selectors)`. `coords.ts`: px ↔ EMU conversion module (single source of truth per Coordinate mapping table).

**Execution note:** Add characterization tests for coordinate math before any compositor code depends on it.

**Patterns to follow:** sample-deck prototype `SETUP` eval (scale for crisp capture) adapted to Playwright `deviceScaleFactor` instead of CSS `scale(2)` where possible.

**Test scenarios:**
- Happy path: load vendored fixture HTML, navigate to slide 1, `screenshotStage()` produces 1280×720 PNG.
- Happy path: `document.fonts.ready` resolves before capture (no timeout on bundled fonts).
- Edge case: slide with `.reveal` animations renders at full opacity after export prep.
- Edge case: `#progress` and `#counter` not visible in stage screenshot after chrome hide.
- Integration: navigate all 27 slides sequentially without error.

**Verification:** Can capture reference PNG for every slide in vendored sample-deck fixture; PNG dimensions match expected size.

---

### U3. OpenXmlSdkTs compositor core

**Goal:** Load template PPTX, add slides, append shapes/images/text to `p:spTree` in z-order, write output file.

**Requirements:** R2, R3, R21 (partial)

**Dependencies:** U1

**Files:**
- `src/pptx/template.ts`
- `src/pptx/slide.ts`
- `src/pptx/relationships.ts`
- `src/pptx/sp-tree.ts`
- `src/pptx/shapes.ts`
- `src/pptx/pictures.ts`
- `src/pptx/ids.ts`
- `test/pptx/sp-tree.test.ts`
- `test/pptx/shapes.test.ts`

**Approach:** `template.ts` opens `blank-16x9.pptx` via `PmlPackage.open` (spike in U1 acceptance: template loads, one slide appended, file validates). `relationships.ts`: monotonic `r:id` allocator across presentation, slide, and image parts; update `[Content_Types].xml` overrides. `slide.ts` clones layout, appends to `p:sldIdLst` with unique slide `id`, returns `SlidePart`. `sp-tree.ts` ordered append API: `appendShape`, `appendPicture`, `appendTextBox`, `appendGroup`. `shapes.ts` builders: solid-fill `roundRect`, linear `gradFill` with explicit `a:gsLst` and `a:lin@ang` (CSS angle conversion per framework research). `pictures.ts`: add `ImagePart`, wire `r:embed`, build `p:pic`. `ids.ts`: monotonic `cNvPr@id` allocator per slide.

**Technical design (directional):**

```
append order: [visual layers back→front] then [text boxes]
each visual layer: p:sp | p:pic | p:grpSp
text: p:sp with cNvSpPr txBox="1", a:noFill, a:spAutoFit or a:noAutofit
```

**Patterns to follow:** OpenXmlSdkTs part navigation (`presentationPart`, `slideParts`, `getXDocument`/`putXDocument`); MS Open XML slide creation samples for relationship wiring.

**Test scenarios:**
- Happy path: create presentation with one slide, one solid-fill rounded rect, write PPTX; file opens without repair.
- Happy path: append `p:pic` from PNG buffer; image visible at correct EMU position.
- Happy path: linear gradient shape with 2 stops renders gradient in PowerPoint (manual spot-check helper).
- Edge case: 10 shapes on one slide get unique `cNvPr@id` values.
- Integration: 3-slide presentation with 2 embedded images opens without repair prompt.
- Error path: missing template file throws descriptive error.

**Verification:** Unit tests pass; manual open of generated single-shape PPTX in PowerPoint shows correct geometry.

---

### U3.5. PPTX-to-PNG renderer and throwaway slide builder

**Goal:** Minimal PPTX→PNG pipeline and single-layer throwaway slide packaging for per-layer diff (KTD5), unblocking U5 before full diff harness.

**Requirements:** R22 (partial)

**Dependencies:** U3

**Files:**
- `src/render/pptx-to-png.ts`
- `src/pptx/throwaway-slide.ts`
- `test/render/pptx-to-png.test.ts`

**Approach:** `pptx-to-png.ts`: LibreOffice `soffice --headless --convert-to pdf` + Ghostscript `pngalpha` at `-r96`. Detect missing LibreOffice and throw with install hint (exit 2). `throwaway-slide.ts`: assemble a single native layer fragment into a one-slide PPTX package for diff rendering. Shared by U5 per-layer gate and U7 full-slide diff.

**Test scenarios:**
- Happy path: render a 1-slide PPTX produces PNG at expected dimensions (~1280×720).
- Error path: missing `soffice` throws descriptive error.
- Edge case: multi-slide input renders all slides when given full deck path (for U7 reuse).

**Verification:** Per-layer diff in U5 can call real renderer without stub.

---

### U4. Text measurement and native text placement

**Goal:** Extract all visible text from each slide as native editable PowerPoint text boxes or table cells, never in raster.

**Requirements:** R5, R6, R7, R8, F1

**Dependencies:** U2, U3

**Files:**
- `src/text/measure.ts`
- `src/text/content-inject.ts`
- `src/browser/text-exclusion.ts`
- `src/text/textbox.ts`
- `src/text/table-text.ts`
- `test/text/measure.test.ts`
- `test/text/content-inject.test.ts`
- `test/browser/text-exclusion.test.ts`

**Approach:** Port and extend prototype `MEASURE` logic: leaf text nodes with `getBoundingClientRect` + `getComputedStyle`. Add: `<th>`/`<td>` table cells, SVG `<text>` elements, `<output>` (calculator), `column-count` list items. `content-inject.ts`: detect known sample-deck `::before` patterns (hero pillars) and inject `<span class="html2pptx-injected">` with matching text before measurement (KTD7). `text-exclusion.ts`: given measured runs + injected spans, apply `visibility:hidden` before raster capture (KTD14); called by U5, not duplicated. `textbox.ts`: map measured runs to `p:sp` txBox XML (font, sz, color, bold, align, uppercase transform per R8). `table-text.ts`: defer full table structure to U6; this unit handles freestanding text boxes only.

**Execution note:** Start with failing tests for leaf text extraction on a minimal HTML fixture, then port prototype logic.

**Patterns to follow:** the sample deck's `export-pptx.mjs` `MEASURE` and text overlay loop; extend selector walk for tables/SVG.

**Test scenarios:**
- Happy path: single `<h1>` produces one text run with correct position, size, color.
- Covers AE6 (partial). Text runs are extracted separately from visual layers; raster capture called with text hidden.
- Happy path: `text-transform: uppercase` applied to exported `a:t` content (R8).
- Happy path: injected `content:` span for hero pillar label appears in measured runs.
- Edge case: transparent text (`alpha < 0.05`) skipped.
- Edge case: SVG `<text>` elements measured and exported as native text boxes.
- Edge case: calculator `<output>` elements at default state produce editable runs (AE4 partial).

**Verification:** Convert a 1-slide HTML fixture with title + bullets; all text selectable in PowerPoint; no text visible in background if raster layer present.

---

### U5. Layer decomposition and diff-gated visual mappers

**Goal:** Core compositor loop: decompose slide into visual layers, attempt native OOXML per layer, per-layer visual diff, raster fallback on mismatch.

**Requirements:** R6, R10, R11, R12, R13, R20, R21, R22

**Dependencies:** U2, U3, U3.5, U4

**Files:**
- `src/compositor/decompose.ts`
- `src/compositor/layer.ts`
- `src/compositor/native-mappers/linear-gradient.ts`
- `src/compositor/native-mappers/rounded-rect.ts`
- `src/compositor/native-mappers/shadow.ts`
- `src/compositor/raster.ts`
- `src/compositor/assemble.ts`
- `src/diff/per-layer.ts`
- `test/compositor/decompose.test.ts`
- `test/compositor/linear-gradient.test.ts`
- `test/diff/per-layer.test.ts`

**Approach:** `decompose.ts` walks `.slide.current` DOM, emits `Layer[]` with bounds, z-index, CSS computed styles, type hint (gradient, rect, shadow, complex). Skip text-only nodes. `linear-gradient.ts` and `rounded-rect.ts` build native `p:sp` fragments. `shadow.ts`: attempt `a:outerShdw`; diff-gate. `raster.ts`: call `text-exclusion.apply()` then Playwright clip capture at 2× scale. `per-layer.ts`: render native fragment via U3.5 throwaway slide + `pptx-to-png`, pixelmatch vs browser crop at KTD13 looser thresholds. Calibrate thresholds on slides 2 and 12 before hero slide 1. `assemble.ts`: orchestrate per-slide loop per KTD5/KTD6 (F1).

**Technical design (directional) — hero slide 1 worked example:**

```
Layers (back→front):
  L0: body/html background gradients → likely raster (radial, multi-stop)
  L1: grid overlay pseudo-element → raster
  L2: hero card roundRect + linear gradient → native attempt
  L3: IBM grad progress mark → native attempt
  ...
Text: all measured runs appended after Ln
```

**Patterns to follow:** Origin mermaid pipeline; framework research z-order and gradient angle mapping.

**Test scenarios:**
- Happy path: solid-fill rounded card with 8px radius exports natively; per-layer diff passes.
- Covers AE1 (partial). Multi-layer hero attempts native for linear portions; radial falls back to raster; full slide assembles.
- Happy path: linear gradient card with 2 stops passes per-layer diff at default threshold.
- Edge case: radial gradient layer fails native diff → raster fallback used; no throw.
- Covers R6 (structural). Raster PNG at measured text centroids has foreground alpha below epsilon on slides 1, 7, 22.
- Edge case: empty layer list produces blank slide with text only.
- Error path: per-layer diff timeout logs warning and uses raster.

**Verification:** Convert slide 1 and slide 12 (simpler card layouts); per-layer decisions logged; output opens in PowerPoint.

---

### U6. Component mappers for sample-deck catalog

**Goal:** Implement mappers for all component types in the origin Component Catalog so the full 27-slide sample deck converts.

**Requirements:** R9, R14, R15, R16, R17, R18, R19, R20

**Dependencies:** U5

**Files:**
- `src/compositor/native-mappers/table.ts`
- `src/compositor/native-mappers/svg.ts`
- `src/compositor/native-mappers/timeline.ts`
- `src/compositor/native-mappers/tags.ts`
- `src/compositor/native-mappers/layout-grid.ts`
- `src/compositor/component-registry.ts`
- `test/compositor/table.test.ts`
- `test/compositor/svg.test.ts`
- `test/integration/sample-slides.test.ts`

**Approach:** `component-registry.ts` maps CSS class patterns to mapper strategies. `table.ts`: native `p:graphicFrame` with `a:tbl`, per-cell `a:tcPr` fills/borders, editable cell text via U4 table path. `svg.ts`: rasterize SVG subtree for chart geometry; extract SVG `<text>` as native overlays (avoid double text per AE2). `timeline.ts`: gradient spine as native or raster; nodes as roundRect; connector stems likely raster. `tags.ts`: roundRect pills with solid fill. `layout-grid.ts`: multi-column card grids via per-card native mappers. Calculator (R19): static capture at default input values; bar segments as native rects or raster chrome; numeric labels via U4.

**Patterns to follow:** Origin Component Catalog slide inventory; sample-deck HTML `data-name` attributes for stable slide identification in tests.

**Test scenarios:**
- Covers AE2. Radar slide: chart raster matches browser; axis/pillar text editable; no duplicate labels.
- Covers AE3. Timeline slide: spine renders; phase card text editable.
- Covers AE4. Calculator slide: default bar widths and colors; output labels editable.
- Covers AE5. Matrix table: cell text editable in PowerPoint table; header styling correct.
- Happy path: 4-up challenge tiles with SVG icons render icons via raster or native stroke.
- Happy path: gap map rows preserve two-cell + arrow layout.
- Happy path: process flow 4 steps with arrows.
- Integration: convert full 27-slide sample-deck fixture without throw; every slide produces output.

**Verification:** Full deck converts end-to-end; spot-check AE1–AE6 slides in PowerPoint.

---

### U7. Visual diff harness and CI pipeline

**Goal:** Automated per-layer and full-slide visual diff with pass/fail reports and CI integration.

**Requirements:** R22, R23, R25, F2

**Dependencies:** U2, U3.5, U5

**Files:**
- `src/diff/full-slide.ts`
- `src/diff/report.ts`
- `src/cli/diff-command.ts`
- `test/diff/pixelmatch.test.ts`
- `test/diff/full-slide.test.ts`
- `.github/workflows/visual-diff.yml`
- `docker/Dockerfile.ci`

**Approach:** Reuse U3.5 `pptx-to-png.ts`. `full-slide.ts`: for each slide, browser reference PNG (U2) vs PPTX render PNG, pixelmatch with KTD10/KTD13 full-slide thresholds. `report.ts`: JSON + human-readable summary, per-slide pass/fail with `data-name` + index, diff PNG artifacts in `--keep` dir. `diff-command.ts`: `html2pptx diff <html> <pptx> [--threshold] [--keep]` (F2). CI workflow: build, convert fixture, run diff, upload artifacts on failure.

**Patterns to follow:** Framework research two-knob threshold tuning; pin LibreOffice version in Docker.

**Test scenarios:**
- Happy path: identical PNGs produce 0 diff pixels at threshold 0.1.
- Happy path: `diff` command on a known-good export exits 0.
- Edge case: 1px offset fails at tight ratio but passes at configured threshold (documents tolerance).
- Edge case: missing LibreOffice produces exit code 2 with install instructions.
- Integration: CI workflow runs on push; produces pass/fail artifact.

**Verification:** `html2pptx diff fixtures/sample-deck/index.html out.pptx` runs in CI Docker image; report lists all 27 slides.

---

### U8. CLI packaging, input validation, and documentation

**Goal:** Production-ready CLI with deck contract validation, exit codes, `--check` flag, and complete documentation.

**Requirements:** R1, R4, R24, R26, R27

**Dependencies:** U1–U7

**Files:**
- `src/cli/convert-command.ts`
- `src/validate/deck-contract.ts`
- `src/cli/exit-codes.ts`
- `README.md`
- `docs/input-contract.md`
- `docs/validation-workflow.md`
- `test/cli/convert.test.ts`
- `test/validate/deck-contract.test.ts`

**Approach:** `deck-contract.ts`: DOM-parse HTML (or cheerio), verify `#stage` exists, ≥1 `.slide`, stage dimensions exactly 1280×720 (error exit 1 on mismatch), slides inside `#stage`, all asset refs resolve relative to HTML directory. `convert-command.ts`: `html2pptx convert <input> -o <output> [--check] [--keep] [--threshold]`. Wire compositor pipeline from U5/U6. `--check` runs U7 full-slide diff after write. `exit-codes.ts` per KTD12. README: install prerequisites (Node, Playwright, LibreOffice), quick start, link to docs. `input-contract.md`: deck HTML shape, asset paths, font requirements. `validation-workflow.md`: how to run diff locally and in CI, interpret reports, tune thresholds.

**Test scenarios:**
- Happy path: `convert` on valid fixture writes PPTX and exits 0.
- Covers F1. Standard conversion end-to-end with exit 0.
- Edge case: HTML with no `.slide` sections exits 1 with contract error message.
- Edge case: missing `#stage` exits 1.
- Edge case: `--check` on failing export exits 4 but retains PPTX file.
- Error path: unwritable output path exits 3.

**Verification:** README quick-start works on clean machine with documented deps; all exit codes documented and tested.

---

## Open Questions

| Question | Status | Resolution path |
|---|---|---|
| Will `node-pptx-png` match LibreOffice fidelity on gradients? | Deferred to implementation | Spike during U7; adopt only if 10-slide golden set passes |
| Exact per-layer decomposition rules for 5-stack hero backgrounds | Deferred to implementation | Iterate in U5 using slide 1 as fixture; log layer decisions |
| Font embedding in PPTX for metric match | Deferred to implementation | Start with theme font name reference; embed if diff shows drift |
| Canonical sample-deck slide count (origin cites 27; Component Catalog indexes slide 28) | Deferred to implementation | Resolve during U2 vendoring; align tests and diff harness to actual `.slide` count |

---

## Sources and Research

**Origin document:** `docs/brainstorms/2026-06-18-html-to-pptx-cli-requirements.md`

**Prior art (external):** the sample deck's `export-pptx.mjs` — layered text-over-background prototype using agent-browser + pptxgenjs; ports text measurement, supersedes whole-slide raster model.

**External research (load-bearing):**
- OpenXmlSdkTs v1.0.11 — TypeScript OOXML SDK (Eric White, 2026); primary compositor library (KTD1).
- Playwright Chromium — browser reference and capture (KTD2).
- LibreOffice headless → PDF → Ghostscript — PPTX→PNG for CI diff (KTD4).
- pixelmatch v7 — per-pixel diff with threshold + ratio gate (KTD10).
- pptxgenjs limitation — no shape gradients (issue #1397); quality floor only.

**Framework references:** MS Open XML slide/shape/gradient docs; python-pptx gradient XML semantics for DrawingML angle mapping.
