# Follow-up: findings from converting nine reveal.js decks

Date: 2026-07-28
Source material: `/Users/simon.lynch/git/tfai/htmldecks/` — nine reveal.js decks, 233 slides
Tool: `html2pptx-cli` @ working tree, `dist/` build

## Summary

Nine real decks were converted, then reviewed twice: a structural pass over the OOXML
and an adversarial pass that rendered each PPTX to PNG and compared it against the
deck in a browser. The two passes produced **~120 findings**, deduplicating to the
**nine defect classes** below.

**Headline: the CLI exits `0` and writes a well-formed PPTX whose slides are
frequently unusable.** Not one of the critical defects surfaced as an error, a
warning, or a non-zero exit. Several decks passed *every* structural check — correct
slide count, no empty slides, 100% heading coverage — while rendering as blank white
pages. **The most valuable change is not any single fix below; it is making silent
loss impossible.**

| # | Defect class | Decks | Worst severity |
|---|---|---:|---|
| 1 | Slide background never emitted → invisible text | 9/9 | critical |
| 2 | Inline SVG loses all geometry | 9/9 | critical |
| 3 | Table cells dropped | 5/9 | critical |
| 4 | CSS transform scale not applied to font size | 2/9 observed, likely all | critical |
| 5 | Bare text nodes dropped (mixed content) | 9/9 | critical |
| 6 | Text runs collide / lose inter-run spacing | 6/9 | major |
| 7 | Content overflows the 13.333in page | 6/9 | major |
| 8 | Non-text shapes and images dropped | 7/9 | major |
| 9 | Hidden elements emitted as visible text | 1/9 | major |

Plus four contract/DX issues (D1–D4) that cost more debugging time than most of the
defects.

Findings are marked **verified** (reproduced here against OOXML or rendered output) or
**reported** (raised by a reviewer with evidence, not independently reproduced).

---

## 1. Slide background is never emitted → light text on white

**Critical. All 9 decks. Verified.**

Cover slides, section dividers and closing slides use near-white type on a dark
ground. The PPTX contains no `<p:bg>` on any slide and `slideMaster1.xml` uses
`<p:bgRef idx="1001"><a:schemeClr val="bg1"/>` (white). The runs keep their light
colours (`F4F4F4`, `C6C6C6`), so those slides render as white pages with barely
visible pale-grey text.

Counts from the reviews: 5 of 14 slides on one deck, 6 of 20 on another, 8 of 27 on a
third, 7 on a fourth. **These slides passed every text-level check** — the runs are
all present and correctly coloured. Only the rendered image reveals it.

A wrinkle worth knowing: in these decks the dark ground comes from an *ancestor*
rule, `.reveal-viewport:has(.slides > section.slide-title.present)`, not from the
section. So "read the slide's own `background-color`" is not sufficient — it is
`transparent`. The painted colour has to be resolved from what is actually behind the
slide box.

**Recommended fix.** Emit a slide background from the computed background painted
behind the `.slide` box (walk ancestors up to `#stage` when the slide itself is
transparent). Support `background-image` gradients as at least a solid approximation.

**Add a guard regardless of the above:** in `diff`, compute contrast between each
run's colour and the colour painted behind it, and fail on near-zero contrast.
Invisible text must never be a silent pass.

## 2. Inline SVG loses all geometry

**Critical. All 9 decks, 31 diagrams. Verified.**

Every `rect`, `path`, `line`, `circle`, connector and arrow marker is dropped; only
`<text>` survives, emitted as free-floating boxes that land on top of one another. One
slide produced 41 overlapping text boxes where a six-step process diagram belongs; a
bar chart lost all four bars, all five gridlines and both axes, keeping only the
labels.

**Root cause — confirmed, and it is upstream of the SVG mapper.**
`--keep` shows the decomposer emits **only `solid-rect` layers, every one resolved
`native`** — not a single `raster` outcome anywhere in a 13-slide deck containing 7
diagrams. So `isDiagramRaster()` and `collectRasterBoxes()` never fire; there is no
raster layer for the SVG mapper to attach to.

Two independent reasons, both in the discovery stage:

1. **Replaced elements are never layer candidates.** `considerElement()` in
   `src/compositor/decompose.ts` only emits a layer when `hasVisualFill(styles)` or
   `hasVisualShadow(styles)` is true — i.e. when the element has a CSS
   `background-color`/`background-image` or a `box-shadow`. An `<svg>`, `<img>` or
   `<canvas>` paints *intrinsic content*, not a CSS background, so it satisfies
   neither test and is silently skipped. `<img>` being present in `DIAGRAM_TAGS`
   never helps, because nothing upstream ever creates the layer.

2. **The component catalog is fixture-specific.** `COMPONENT_ROOT_SELECTORS`
   (`src/compositor/component-discovery.ts`) resolves to `table.matrix`,
   **`svg.radar`** and `.tag`, plus registry entries derived from the sample deck.
   A generic `<svg>` is therefore not a component either. In practice the tool
   rasterises only the sample deck's radar chart; every other diagram is ignored.

This was verified twice over: replacing each `<svg>` with a pre-rendered PNG `<img>`
in the source made no difference — 7 images in, `ppt/media/` empty, diagram absent
from the rendered slide — because `<img>` is skipped for exactly the same reason.
**No caller-side workaround can recover diagrams; this needs a CLI fix.**

**Recommended fix.**
1. Treat replaced/intrinsic-content elements as raster layer candidates regardless of
   CSS background. In `considerElement()`, before the leaf-text branch, emit a layer
   for `img`, `svg`, `canvas`, `video` and `picture` above a minimum size, and do not
   descend into their subtrees. `classifyType()` already returns `complex` for them
   (no fill), which routes to raster.
2. Then handle the double-render risk: with the subtree rasterised, the SVG's own
   `<text>` will still be measured as native runs and painted on top of glyphs already
   baked into the raster. `svg.ts` already models this via `textExclusions` for the
   radar; generalise it, or exclude descendant text whenever an ancestor rasterises.
3. Widen the component catalog beyond the fixture, or drop the catalog requirement for
   plain `<svg>`.
4. Scale SVG text by the effective `viewBox` → CSS-pixel ratio. These SVGs declare
   `viewBox="0 0 1180 232"` with `width="100%"`, so `font-size="10"` is ~10 user
   units, not 10 CSS px; labels were emitted up to ~3x their true size.
5. **Fail closed:** if a diagram's raster layer is missing, do not emit its text
   overlays either. A missing diagram is recoverable; a scrambled one silently
   misinforms.

## 3. Table cell text is dropped

**Critical. 5 of 9 decks. Verified — root cause identified.**

Cells whose content is wrapped in an inline element survive; cells holding a bare text
node do not:

```html
<td><strong>Provenance</strong></td>              <!-- exported -->
<td>Modules sourced from the registry</td>        <!-- silently dropped -->
```

One deck lost 58 of 99 cells; another lost 10 of 14 including both column headers and
all four row labels. Header rows export as dark rectangles containing no text.

**Root cause.** `src/text/table-text.ts` classifies any run whose `tag` is `td`/`th`
as a table run; `partitionTableRuns()` splits them out; `src/text/textbox.ts:252`
consumes **only** `freestanding`. The table branch is an empty placeholder:

```ts
/** Placeholder for U6 native table cell placement. */
export function appendTableCellRuns(): void {
  // U6: map table runs into p:graphicFrame / a:tbl
}
```

Table text is deferred by design and discarded meanwhile. `<strong>`-wrapped cells
survive only incidentally — their run carries `tag: 'strong'`, so `isTableCellRun`
returns false. That inconsistency is what made the loss so hard to spot: tables look
*partly* populated rather than empty.

**Recommended fix.** Implement `appendTableCellRuns()` as a real `p:graphicFrame` /
`a:tbl` emitter. Interim, one line: route table runs into the freestanding text-box
path so cells export as positioned text boxes — visually imperfect but lossless, which
is the right default. Until then, `warn` with the dropped-cell count, or refuse to
exit `0` on a deck containing `<table>`.

## 4. CSS transform scale is applied to geometry but not to font size

**Critical. Verified by reviewer measurement.**

When the slide subtree carries a CSS `transform: scale(s)`, shape geometry is scaled
but font sizes are not. Every text run then renders ~1/s wider than the box measured
for it, so text collides with its neighbours and overruns the page. At `s = 0.88` this
is a consistent ~14% overflow.

This is likely the single upstream cause of a large share of defect classes 6 and 7 —
worth fixing before either.

**Recommended fix.** Resolve the accumulated transform scale at measure time and apply
it to font size as well as to geometry (`src/text/measure.ts`, `src/coords.ts`).
Add a regression test with a scaled stage.

## 5. Bare text nodes adjacent to inline elements are dropped

**Critical. All 9 decks. Verified — 730 fragments recovered when worked around.**

```html
<b><span id="res-hours">7,000</span> hrs/yr &asymp; <span id="res-fte">4</span> FTEs</b>
```

exports as two runs, `7,000` and `4`. The literal ` hrs/yr ≈ ` and ` FTEs` are gone,
so the figure reads `7,000 4` with no units. The same mechanism strips sentence
fragments around inline `<em>`/`<strong>`/`<span>`.

**Root cause (probable).** Run collection keys off elements that have direct text
(`directText()`, `src/text/measure.ts:149`); a text node with element siblings never
becomes a run of its own.

**Recommended fix.** Treat each non-whitespace direct text node as its own run,
anchored to a `Range` over that node. `Range.getClientRects()` gives correct
per-fragment geometry and handles line-wrapped fragments, which an element-level model
cannot. **Fix together with defect 6** — see below.

## 6. Runs collide and inter-run spacing is lost

**Major. 6 of 9 decks. Verified.**

Each inline fragment becomes its own `wrap="none"` text box, and each box's text is
trimmed. Adjacent boxes are then butt-joined, so `<em>No</em><span> IaC expertise</span>`
renders `NoIaC expertise`; other examples: `At1,000applications`, `3xfaster`,
`workflowdule lifecycle` (overlap, not just missing space).

**Recommended fix.** Group runs that share a line box into a single `<a:p>` with
multiple `<a:r>` children, instead of one text box per run. That is the correct model
for inline formatting and resolves 5 and 6 together — and it is the reason to fix them
as one change: per-fragment runs are only safe once same-line fragments compose into
one paragraph.

## 7. Content overflows the 13.333in page

**Major. 6 of 9 decks. Verified.**

Text boxes measured out to 14.98in on a 13.333in page and are clipped. One slide's
entire summary callout was positioned *below* the bottom of the page and is wholly
invisible; another was clipped in half. Largely downstream of defects 4 and 6, plus
`font-weight: 300` not being emitted (headings fall back to Regular, which is wider).

**Recommended fix.** Emit font weight. Clamp emitted geometry to the slide box, and
`warn` whenever a run's bounding box falls outside it — an off-page element is always a
bug, never intent.

## 8. Non-text shapes and images are dropped

**Major. 7 of 9 decks. Verified.**

- Bullet markers, horizontal rules, legend colour swatches and card borders are absent;
  list items land at inconsistent x positions, giving staircase indentation.
- `ppt/media/` was empty for some decks that reference `.svg` logos, and contained a
  single image for others. A raster pipeline assuming PNG/JPEG will silently skip SVG
  `<img>` sources.
- Content outside a `.slide` (persistent footers, logos) is never captured. Worth
  stating explicitly in the input contract; a `data-chrome` opt-in that stamps an
  element onto every slide would be a genuine improvement.
- One deck gained **three pale-yellow bars that exist nowhere in the source**
  (`srgbClr FDF3C4`; `grep -rni fdf3c4` over the repo returns nothing). Invented
  geometry is worse than dropped geometry — worth a targeted look.

## 9. Hidden elements are emitted as visible text

**Major. 1 deck. Reported.**

An element explicitly hidden in the source HTML was exported as large visible slide
text, duplicating a heading. Relatedly, a reveal.js fragment (a stepped code-highlight
copy) was captured and exported as a duplicated code block, the second copy running
2in off the bottom of the page.

**Recommended fix.** Honour `hidden`, `display:none`, `visibility:hidden` and
`aria-hidden` at capture time for *all* elements, and document how fragment/step
mechanisms are expected to be handled.

---

## Contract and developer-experience issues

### D1. The inline-script allowlist is hardcoded to the sample deck

`src/validate/deck-contract.ts:isAllowedDeckScript` admits a script only if it contains
the literal `getElementById('in-queue')`, or both `querySelectorAll('.slide')` and
`location.hash`. Everything else is **silently removed**.

None of the nine decks matched. Every interactive slide therefore exported in its
pre-script state — empty bars, empty `<output>`s, `-` placeholders — with no warning
and exit `0`.

**Fix.** `warn` for every dropped script with a total in the summary. Better, replace
string-matching with an explicit opt-in (`--allow-inline-scripts`, or a
`data-html2pptx-run` attribute). Matching on the fixture's variable names does not
generalise.

### D2. `waitForCalculatorDefaults` is fixture-specific and costs 30s per slide

`src/browser/export-prep.ts:65` fires whenever `#in-queue` exists **anywhere in the
document** — for a deck where all slides share one DOM, that is every slide — then
waits for `#out-queue`, `#val-manual`, `#val-agent` to be non-empty. Decks exposing
those figures under other ids can never satisfy it.

Measured: a 16-slide deck took **500s** vs **9s** once satisfiable; a 94-slide deck
took 462s vs 57s. On expiry it logs and **continues**, capturing a knowingly unsettled
slide.

**Fix.** Scope to the current slide, make the selectors configurable (or infer
"interactive" from `<input>`/`<output>` presence), and treat expiry as an error.

### D3. Slide navigation contract is undocumented and off-by-one against reveal.js

`slide-nav.ts` uses a **1-based** `#/n` hash and waits for `.slide.current`. reveal.js —
the most likely source of deck-shaped HTML — uses a **0-based** hash and marks the
active section `present`. Similar enough to look compatible; the only symptom is a 15s
`waitForFunction` timeout.

**Fix.** State the hash base and required `current` class in `docs/input-contract.md`,
and on timeout report what *was* found (`N .slide elements, none with .current`)
instead of a bare Playwright timeout.

### D4. Speaker notes are not exported

Notes on nearly every source slide do not reach the PPTX, which supports `notesSlide`
natively. For these decks the notes are the majority of the authored content.

**Fix.** Map a configurable selector (default `aside.notes`) into `notesSlide`.

### D5. SVG `<animate>` is not allowlisted — correct, worth documenting

Stripping SMIL yields a deterministic frame at each element's base attribute values.
Allowlisting it would make capture nondeterministic: the same slide would export
differently per run depending on animation phase. Document under "Unsupported".

---

## Fixes applied in this working tree (2026-07-28, later the same day)

Seven of the defects above are now fixed in `src/`, verified against the unit suite
(254 tests, 33 files, all passing) and against the sample fixture's visual diff
(mean 2.066% vs 2.075% on main — marginally better; note the fixture diff fails its
1% threshold on this machine on main too, so that gate is environment-sensitive).

1. **Defect 8 (images): `img` added to `DECK_ALLOWED_TAGS`**
   (`src/validate/deck-contract.ts`). sanitize-html's defaults omit `<img>`, so every
   image — including the `data:` URIs the input contract promises to embed — was
   stripped before the compositor ever ran. This one-word omission emptied
   `ppt/media/` for whole decks.

2. **Defect 2 (upstream half): replaced elements are now raster layer candidates**
   (`src/compositor/decompose.ts`). `considerElement()` emits a layer for
   `img`/`svg`/`canvas`/`video`/`picture` regardless of CSS background, without
   descending into their subtrees. Catalog components (`svg.radar`) still take their
   mapper path via `isInsideComponent`. l100 layer outcomes went from
   `{native: 37}` to `{native: 37, raster: 20}`; `ppt/media/` from 0 to 18 entries.

3. **Defect 6 (collisions): same-line fragments compose into one multi-run box**
   (`src/text/textbox.ts` + `src/pptx/sp-tree.ts`). `TextBoxOptions.runs` emits a
   sequence of individually formatted `<a:r>` inside a single paragraph;
   `groupSameLineRuns()` merges horizontally adjacent single-line runs (vertical
   overlap ≥60% of the smaller box, gap ≤0.75em, slight-overlap tolerance 2px; SVG
   `<text>` excluded). Sequential runs in one paragraph cannot collide by
   construction. Verified: the l100 callout that rendered
   "Four risks that compoundwithout…" now reads correctly.

4. **Defect 7 (partial, weights): weight-specific face names**
   (`src/text/textbox.ts:faceForWeight`). Weights 100/200/300/500 now emit the named
   face ("IBM Plex Sans Light", "… Medm") instead of the bare family, which
   PowerPoint was substituting with the wider Regular. The ≥600 → `b="1"` path is
   untouched (calibrated; tests pin it). Renderers without the named face fall back
   to the family — no worse than before.

5. **Defect 6 (boundary spaces): measurement now records boundary-space flags**
   (`src/text/measure.ts`). Run text is collapsed AND trimmed at measure time, so
   the space between "guardrails " and `<span>as policy.</span>` was unrecoverable
   downstream - the merged line rendered "guardrailsas policy." Runs now carry
   `spaceBefore`/`spaceAfter`, and the same-line merge consults them. (The measured
   gap cannot be used alone: the left box's width usually already includes the
   trailing space's advance, so the gap reads as zero.)

6. **Defect 8 (white-box logos): replaced elements are captured in context**
   (`src/compositor/raster.ts`). Isolation capture hides every other overlapping
   layer, then clips the alpha-less stage screenshot - a white SVG logo on a dark
   cover is photographed on the white page and embeds as a solid white rectangle.
   Replaced-element layers skip the isolation pass; the backdrop pixels baked into
   the PNG are identical to the native fill painted beneath, so the double-paint is
   invisible.

7. **Defect 4 (transform scale): font metrics now follow the visual scale**
   (`src/text/measure.ts`). Computed font-size is pre-transform while
   getBoundingClientRect is post-transform, so under a scaled stage every run
   rendered 1/scale too large inside a correctly scaled box - the deck-wide
   overflow-and-collide engine. The accumulated scale is derived per element from
   the transformed-box/layout-box ratio and applied to font size and
   letter-spacing. Unscaled decks (the fixture) are unaffected (ratio = 1).

Still open from the list above: defect 1 (slide backgrounds — worked around
caller-side), the SVG-mapper half of defect 2 (`viewBox` font scaling for inline
SVG text overlays), defect 3 (table cells — `appendTableCellRuns()` still a
placeholder; worked around caller-side by span-wrapping cell text), defect 9,
and all of D1–D4.

---

## The one change worth making first

Every critical defect here is silent: exit `0`, a well-formed file, missing or
invisible content. Before any individual fix, make loss observable:

1. **Count and report what was dropped** — table cells, scripts, images,
   un-rasterised SVG subtrees, off-page boxes — in the run summary, with a non-zero
   exit past a threshold.
2. **Add visual assertions to `diff`**: contrast of each run against what is painted
   behind it, and a bounding-box check against the page. Either would have caught
   defects 1, 2 and 7 before a human ever looked.
3. **Stop treating "timed out; continuing" as success.**

`diff` is the natural home for 1 and 2. Had it enforced them, this entire review would
have been unnecessary.

---

## Workarounds applied downstream (context, not recommendations)

The caller now pre-processes decks to dodge several of the above. These are
workarounds for CLI defects, not fixes, and each has a cost:

| Defect | Workaround | Cost |
|---|---|---|
| D1 | Render the deck in a browser and snapshot the computed DOM, so no scripts are needed | none |
| 5 | Wrap bare text nodes in `<span>` | **worsens defect 6** — more sibling boxes to collide |
| 6 | Pin fragment-boundary spaces as NBSP | fragile; real fix is paragraph composition |
| 3 | Wrap bare text in `td`/`th` in a `<span>` | none |
| 1 | Probe the painted background per slide, inject a full-bleed layer | none |
| 2 | Screenshot each `<svg>`, embed as a PNG `<img>` | **diagram text is no longer editable** |
| 8 | Copy the deck footer into every section | none |

The SVG workaround is the one to weigh: it trades the tool's core promise
(native, editable output) for correctness. Fixing defect 2 properly would let callers
drop it.

---

## Corrections: defects wrongly attributed to the CLI

A later review round reported several defects as converter bugs that were in fact
caused by the CALLER's pre-processing. Recording them so this document does not send
anyone hunting in the wrong file:

- **"Table header row is invisible - the dark header band was never emitted."**
  The CLI emits the band correctly. The caller was injecting `z-index: 1` onto every
  slide-child to lift content above an injected backdrop, which re-ordered the emitted
  layers so the table's white card painted OVER its own header band. Removing the
  z-index injection (and giving the backdrop `z-index: -1` instead) fixed it with no
  CLI change.
- **"The deck footer is placed at the end of the content flow instead of pinned to
  the slide bottom."** Same cause: the caller forced `position: relative` onto section
  children, dropping the absolutely-positioned footer back into flow.
- **"Content is inset ~6% too far."** The caller reproduced reveal's margin as
  `1 - 2*margin`; reveal actually applies `1 - margin` (measured `scale(0.94)` at
  margin 0.06). A converter-side geometry bug was suspected first; it was not one.

The general lesson for triage: when a deck is pre-processed before conversion, rule the
pre-processor out before filing against the compositor. Two of the three above looked
exactly like the genuine background-not-emitted defect (#1).

## Remaining after 10 CLI fixes (measured on the final export)

Verified by rendering each PPTX and comparing against the source deck at a true
1280x720. Everything below is known and reproducible; nothing here is silent.

1. **Dense slides can push their last element off the bottom.** PowerPoint renders
   IBM Plex slightly wider than Chrome measures it, so list items that fit on one
   line in the browser wrap to two in the export; the extra lines accumulate and the
   final callout lands below the canvas. Confirmed on l100 slide 6 and ~5 l300
   slides. The weight fix (#4) reduced this but did not remove it - the residue is
   renderer-side advance width, which only a measure-in-the-target-renderer loop or a
   post-layout shrink-to-fit pass can fully close. **This is the highest-value
   remaining fix**, because it is the only one that still loses content.
2. **Flex/grid-positioned pseudo-elements are not exported.** Absolutely-positioned
   ones now are (list bullets, accent squares). A flex marker has `left`/`top: auto`,
   so its box cannot be derived and emitting it anyway paints it over its own text -
   deliberately skipped. Affects column-heading rules and legend swatches.
3. **Hairline rules rasterise in the page background colour.** A 2px divider whose
   colour comes from a border exports as a 2px image of the container's background,
   i.e. invisible. 3 occurrences across 233 slides.
4. **One shape per rendered line.** Visually correct, but multi-column slides
   interleave in XML reading order and paragraphs are not editable as blocks.
5. **Speaker notes are still dropped** (D4). For these decks the notes are the
   majority of the authored content.

## Still worth fixing in the CLI (unchanged by the above)

- Pseudo-element decorations (`::before` colour swatches, kicker rules) are not
  exported, so legends lose their colour keys.
- Every rendered line is emitted as its own absolutely-positioned shape, so
  multi-column slides interleave in XML reading order and paragraphs are not editable
  as blocks. Fine visually; poor for anyone editing the deck afterwards.
- Table cells still route through the `appendTableCellRuns()` placeholder (#3); the
  caller works around it by wrapping cell text in spans.

## What this review did not check

- Native mappers beyond tables and SVG (gradients, shadows, sliders, timelines).
- Font embedding/substitution in PowerPoint proper — all visual checks went through
  LibreOffice, which may differ.
- Whether the exported text boxes are practical to *edit*, as opposed to merely present.
- Decks outside this set: all nine share one theme and authoring style, so
  theme-specific behaviour cannot be separated from general behaviour here.
- Any finding marked "reported" was not independently reproduced.
