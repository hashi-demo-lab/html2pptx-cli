# Follow-up round 2: pixel-fidelity defects and fixes

Date: 2026-07-28 (later than `2026-07-28-reveal-deck-conversion.md`, which covers round 1)
Material: nine reveal.js decks, 233 slides, under `/Users/simon.lynch/git/tfai/htmldecks/`
Method: every finding below was produced by rendering BOTH sides at a true 1280x720 and
comparing images — source via Playwright, export via `soffice --convert-to pdf` + `gs`.
Structural (OOXML-only) checking missed most of these; several slides passed every text-level
assertion while rendering visibly wrong.

## Why round 2 exists

Round 1 fixed content LOSS (missing tables, dropped diagrams, invisible text). Round 2 is about
content that is present but *wrong*: misplaced, mis-weighted, duplicated, or drawn with the
wrong geometry. These are the defects a reader notices immediately and a text-diff never sees.

---

## Fixed in the CLI

### 1. Text boxes used the BORDER box, so padded text printed on its own marker
**`src/text/measure.ts`.** Single-line runs were emitted at the element's border box. Text is
drawn at the box's left edge (`lIns=0`), so any element with `padding-left` had its glyphs
shifted left by that padding. On list items — where the padding exists precisely to hold the
bullet — the text landed **on top of its own marker**. Widespread: every bulleted list in every
deck.

Fixed by emitting the CONTENT box, then further by anchoring to the glyph INK box
(`Range.getClientRects()`), which also handles the flex case below.

### 2. Flex-offset text ignored its leading marker
Same symptom, different cause: an eyebrow/kicker is a flex container whose `::before` square is
the first flex item, so the text starts after marker + gap. The content box starts at the
marker, so the label rendered as `■NTERPRISE …` instead of `■ ENTERPRISE …`. Anchoring runs to
glyph ink fixes both cases uniformly — ink is where the text actually paints, whatever the
layout mechanism.

### 3. Pseudo-elements were never emitted for leaf-text elements
**`src/compositor/decompose.ts`.** `considerElement()` returned early for leaf-text elements, so
their `::before`/`::after` never became layers — no bullet markers, no accent squares, no legend
swatches anywhere. Two bugs stacked: once emitted, they were still dropped because the text
stage sets `visibility:hidden` on measured elements and the pseudo inherits it, so `readStyles`
returned null. Needs `ignoreExclusionHiding`.

Emission is deliberately restricted to **absolutely-positioned** pseudos. A flex/in-flow marker
has `left/top: auto`, so `pseudoBounds` falls back to the parent rect and paints the marker
across its own text. A missing hairline is better than a rule struck through a heading.

### 4. Text exclusion hid the element, not the ink
**`src/browser/text-exclusion.ts`.** Exclusion used `visibility:hidden`, which also hides the
element's background, border and shadow. A card whose text is its only child IS a measured text
element, so the card vanished from the raster: an all-white capture, after which the native
candidate diffed at 1.0 and fell back to that same white raster. Now zeroes the glyph ink
(`color`/`-webkit-text-fill-color: transparent`) so the box keeps painting.

`isTextExcluded()` was updated to match, and one test that asserted the *mechanism*
(`visibility === 'hidden'`) now asserts the *behaviour* (ink suppressed).

### 5. `roundRect` with no `adj` inherits a heavy preset curve
**`src/pptx/shapes.ts`, `native-mappers/rounded-rect.ts`.** The mapper passed `undefined` when
the CSS radius was 0, and a `roundRect` without `<a:gd name="adj">` uses PowerPoint's preset
default of **16667** (~16.7% of the short side). Square cards therefore rendered with dramatic
rounded corners. Invisible until shapes gained borders — then obvious. Zero now emits `rect`
geometry; an explicit 0 is not the same as omitting the value.

### 6. Borders were never emitted
Layers carried no border information, so a card drawn as "white fill + 1px grey border" exported
as a flat white block. `LayerStyles` now carries a uniform border and `buildSolidRoundRect`
emits `<a:ln>`.

### 7. `deviceScaleFactor: 1` plus a nearest-neighbour upscale
**`src/browser/context.ts`, `src/browser/capture.ts`.** `clipStagePng` took a 1x screenshot and
enlarged it with `scalePngNearest`, so `RASTER_CAPTURE_SCALE = 2` produced a blocky 2x
enlargement of 1x pixels — bigger files, no more detail. Every logo and diagram looked soft.
Now captures at `deviceScaleFactor: 3` and crops in real device pixels; `options.scale` only
makes up a genuine shortfall.

### 8. CSS transform scale was applied to geometry but not to font size
Under a scaled stage every run rendered ~1/scale too large inside a correctly scaled box, so
text collided and overran the page. Font size and letter-spacing now follow the accumulated
visual scale.

### 9. Boundary whitespace was destroyed by measurement
Run text is collapsed AND trimmed, so the space in `<strong>…:</strong> rest` was unrecoverable
downstream and the fragments butt-joined (`workflow:module`). Runs now carry
`spaceBefore`/`spaceAfter`, honoured when same-line fragments are composed. The flags must also
be set on the **line-split** path — wrapped body copy is emitted one run per line, and setting
them only on the single-line path left most real prose still joined.

### 10. Same-line fragments were separate `wrap="none"` boxes
Rendered widths exceed measured widths under font substitution, so neighbouring boxes overprint.
Same-line runs are now composed into ONE box with multiple `<a:r>` children, where glyphs cannot
collide by construction.

### 11. Weight-specific faces were emitted but not embedded
`faceForWeight` maps 300 to `IBM Plex Sans Light`, but only Regular/SemiBold/Mono were
registered in `IBM_PLEX_FONT_FACES`. The file therefore travelled without the face it asks for
and renderers substituted a host Light — a hairline next to Chrome's variable-font 300, so every
300-weight heading read as a different, lighter typeface. `IBMPlexSans-Light.ttf` was already
sitting in the fixture fonts directory; it is now registered.

### 12. The slider mapper is hardcoded to the fixture
**`native-mappers/slider.ts`** assumes the input's own height IS the 4px rail and draws a 14px
circular thumb. A deck with a 16px input, a 4px track and a square thumb renders as a fat blue
bar. Attempting to measure the real geometry does NOT work: Chrome does not expose
`::-webkit-slider-runnable-track` / `::-webkit-slider-thumb` to `getComputedStyle` — it returns
the input's own box (a "16px track" and a "228px thumb"), so any reconstruction from those
numbers is fiction.

**Recommendation:** either read the deck's stylesheet rules directly (`document.styleSheets`,
looking for those pseudo selectors) or drop the native path and let the control rasterise. The
caller now rasterises range inputs for exactly this reason.

---

## Caller-side (adapter) defects — recorded because they LOOK like CLI bugs

Anyone triaging these decks will hit them; all were mistaken for converter faults first.

| Symptom | Real cause |
|---|---|
| Every list item wrapped one line early, last element pushed off the slide | `reset.css` excluded → UA default `ul { padding-inline-start: 40px }` narrowed every list |
| All content ~6% too small and over-inset | reveal applies `1 - margin` (0.94), not `1 - 2*margin` |
| Line boxes ~20% too tall, dense slides overflowing | `reveal.css` sets `line-height: 1` on `.reveal-viewport`; without it everything falls back to `normal` |
| Flex cards refusing to shrink, running off the page | Boundary spaces pinned as NBSP removed the line-break opportunity, inflating min-content width |
| Section dividers ~185px too high | Adapter shim set `justify-content: flex-start` at higher specificity than the theme's `.slide-section { justify-content: center }` |
| Table header band invisible; footer mid-slide | Adapter injected `z-index: 1` on slide children, reordering emitted layers; and forced `position: relative`, dropping the absolutely-positioned footer into flow |
| Code block rendered two or three times, running off the slide | reveal's highlight plugin emits one `<code>` per `data-line-numbers` step; a static snapshot keeps them all |
| Diagram exported blank, cover text ghosting into other rasters | Screenshotting with all sections force-visible captures neighbouring slides; and `elementHandle.screenshot()` returns an all-white bitmap for some inline SVG — a page clip at the same rect does not |

---

## Verification worth building into the tool

A checker was written for this round that reads every exported slide and reports:
- markers whose x is at or past the text they belong to (bullet-on-text collisions),
- text boxes escaping the 13.333x7.5in page.

It exits non-zero on any hit. Result on the current build: **0 marker collisions across all
233 slides.** This is the kind of assertion `diff` should own — it catches a whole defect class
without a human looking, and it caught two regressions I had introduced.

Recommended additions to `diff`, in value order:
1. Contrast of each run against the colour painted behind it (catches invisible text).
2. Bounding-box containment (catches off-page and clipping).
3. Marker/text collision as above.
4. A count of dropped elements — table cells, scripts, images, un-rasterised subtrees.

---

## Round 3 additions

### 13. Per-layer diff gate was structurally disabled by the 3x capture
Raising `deviceScaleFactor` to 3 made the browser reference crop three times the size of the
native candidate (LibreOffice renders the throwaway comparison slide at 1x). `compareLayerImages`
hit its dimension-mismatch branch and returned `diffPixelRatio` **exactly 1** for every native
candidate, so no pixels were ever compared and every solid-rect layer fell back to raster -
silently losing native, editable output across all nine decks.

`normalizeCropSizes()` now downscales the larger crop before pixelmatch. Slide-2 layer decisions
go from every card rastered at ratio 1 to all nine native at ratio 0.

**Worth internalising:** a diff of *exactly* 1.0 repeated across every layer is a sentinel, not a
measurement. It was visible in `--keep` output and read as "the candidates are wrong".

### 14. Images were re-screenshotted instead of embedded
A backdrop repeated across 94 slides produced 94 separate multi-megabyte media parts, because each
capture yields slightly different bytes and `addImagePart`'s content dedupe therefore never fires.
`readOriginalImageBytes()` embeds the source bytes for `data:` and local `file:` images directly.

Measured: 7.0MB -> 3.7MB on one deck, 60MB -> 28MB across the set, **with capture still at 3x**.
This is a quality increase, not a trade - the embedded image is the original rather than a
screenshot of it. Do not lower the capture scale to control size.

### 15. Whitespace normalisation destroyed code-block line breaks (caller-side)
The adapter wraps bare text nodes in spans to survive the drop-bare-text defect, normalising
boundary whitespace as it goes. Inside `<pre>`, that whitespace IS the newlines: six lines of
shell config collapsed onto two that then ran off the slide. Skipping `<pre>` entirely is not the
fix either - the bare text (variable names, `=`) then hits the original defect and disappears.
Preformatted text must be wrapped **verbatim**.

Both failure modes were caught only by rendering. The automated checker flagged the right slide
for the wrong reason: it saw boxes past the page edge, not the collapsed lines that caused them.

## Still open

- **Slider native mapper** — see 12. Currently worked around by rasterising the control.
- **Flex/grid-positioned pseudo decorations** — column-heading rules, legend swatches. Skipped
  deliberately rather than drawn in the wrong place.
- **Hairline rules rasterise in the page background colour** — a 2px divider whose colour comes
  from a border exports as a 2px image of the container's background. 3 occurrences in 233 slides.
- **One shape per rendered line** — visually correct, but multi-column slides interleave in XML
  reading order and paragraphs are not editable as blocks.
- **Speaker notes are still dropped** — no `notesSlides` part is written.
- **Dense slides can still crowd the footer** — residual renderer-vs-Chrome advance width.
