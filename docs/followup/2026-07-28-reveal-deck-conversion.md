# Follow-up: findings from converting nine reveal.js decks

Date: 2026-07-28
Source material: `/Users/simon.lynch/git/tfai/htmldecks/` — nine reveal.js decks, 233 slides
Tool version: `html2pptx-cli` @ working tree, `dist/` build

## What this is

A log of every defect found while converting a real-world deck set to PPTX, with a
recommended fix for each. Findings are separated into **verified** (reproduced
directly against the OOXML or the source) and **reported** (raised by a reviewer,
plausible, not independently reproduced here).

Totals: **37 findings — 19 critical, 14 major, 4 minor.** The critical ones are all
silent: the CLI exits `0`, writes a PPTX, and the content is missing or invisible.
That is the single most important theme below.

## How the findings were produced

1. Each deck was adapted to the input contract, converted, and the resulting
   `.pptx` unzipped and inspected at the `ppt/slides/slideN.xml` level.
2. A validation pass per deck compared slide counts, headings, and `<a:t>` text
   against the source HTML.
3. An adversarial pass per deck rendered the PPTX to PNG via
   `soffice --headless --convert-to pdf` + `gs`, and compared the images against the
   deck as rendered in a browser.

Step 3 found defects that step 2 could not. Several slides passed every XML-level
check — correct run counts, no empty slides, 100% heading coverage — while rendering
as a **blank white page**. Any future automated validation needs a visual stage;
run-count assertions actively mislead.

---

## Critical

### C1. Table cell text is silently dropped

**Status: verified.** Affects 6 of 9 decks. In one deck 58 of 99 table cells were
lost; whole columns and every header row disappeared, leaving tables that render as
a column of one-word labels or as empty coloured bands.

Cells whose content is wrapped in an inline element survive; cells holding a bare
text node do not:

```html
<td><strong>Provenance</strong></td>   <!-- exported -->
<td>Modules sourced from the registry</td>  <!-- silently dropped -->
```

**Root cause.** `src/text/table-text.ts` classifies any run whose `tag` is `td`/`th`
as a table run, `partitionTableRuns()` splits those out, and `src/text/textbox.ts:252`
consumes **only** `freestanding`. `appendTableCellRuns()` is an empty placeholder:

```ts
/** Placeholder for U6 native table cell placement. */
export function appendTableCellRuns(): void {
  // U6: map table runs into p:graphicFrame / a:tbl
}
```

So table text is deferred by design and discarded in the meantime. The reason
`<strong>`-wrapped cells survive is incidental: their run carries `tag: 'strong'`,
so `isTableCellRun` returns false and they fall through to the freestanding path.
That inconsistency is what makes the loss so hard to spot — tables look *partly*
populated rather than empty.

**Recommended fix.** Either:

- **(preferred)** implement `appendTableCellRuns()` as a real `p:graphicFrame` /
  `a:tbl` emitter; or
- **(interim, small)** stop discarding: route table runs into the freestanding
  text-box path so cells export as positioned text boxes. Visually imperfect but
  lossless, which is the right default.

Until one of those lands, **the CLI should refuse to exit `0` on a deck containing
`<table>`**, or at minimum emit a `warn` naming the dropped cell count. Silent loss
of 58 cells is worse than a hard failure.

### C2. Bare text nodes adjacent to inline elements are dropped

**Status: verified.** Recovered **579 text fragments** across the nine decks once
worked around (348 in one deck alone).

```html
<b><span id="res-hours">7,000</span> hrs/yr &asymp; <span id="res-fte">4</span> FTEs</b>
```

exports as two runs — `7,000` and `4`. The literal ` hrs/yr ≈ ` and ` FTEs` are gone,
so a figure reads `7,000 4` with no units. Same mechanism strips sentence fragments
around inline `<em>`/`<strong>`/`<span>`.

**Root cause (probable).** Run collection keys off elements with direct text
(`directText()` in `src/text/measure.ts:149`); a text node that has element siblings
appears not to become a run in its own right.

**Recommended fix.** During measurement, treat each non-whitespace direct text node
as its own run anchored to a `Range` over that node, rather than attributing text to
elements. `Range.getClientRects()` gives correct per-fragment geometry and handles
line-wrapped fragments, which an element-level model cannot.

### C3. Slide/section backgrounds are not emitted, making light text invisible

**Status: reported (multiple decks, consistent).** Dark cover slides and section
dividers export with their text colour preserved but their background dropped, so
near-white text lands on a white page. The slide is *not* empty — the runs are all
present and correct in the XML — it is simply unreadable. This is precisely the case
that passes every text-level check.

**Recommended fix.** Emit the computed `background-color` / `background-image` of the
`.slide` element (and of any full-bleed child) as a slide background fill or a
backing rectangle. Add a contrast assertion in `diff`: if a run's colour has
near-zero contrast against the emitted background behind it, fail with a distinct
exit code. Invisible text should never be a silent pass.

### C4. Inline SVG loses all geometry; only labels survive

**Status: reported, corroborated across decks.** Diagram slides export as a pile of
overlapping free-floating text boxes — every `rect`, `path`, connector, arrow marker
and panel is gone. One reviewer counted 41 text boxes printed on top of each other
where a six-step process diagram should be.

`src/compositor/native-mappers/svg.ts` sets `rasterizeSubtree: true` and keeps
`${rootSelector} text` as native overlays, so the intent is right — geometry
rasterised, text native. In practice the raster layer appears not to reach these
decks' SVGs, leaving the overlays orphaned.

**Recommended fix.** Establish why the raster is absent for these SVGs (candidates:
the mapper not matching because the `<svg>` is not the component root; the raster
failing on `viewBox`-scaled SVG with `width="100%"`; the subtree being rasterised but
placed at zero size). Then: **if the raster layer is missing, do not emit the text
overlays either** — a missing diagram is recoverable, a scrambled one silently
misinforms. Fail loudly instead.

---

## Major

### M1. Inline runs are emitted as separate `wrap="none"` boxes and collide

**Status: reported, and partly self-inflicted — see note.** Bold lead-ins overprint
the text that follows; callout text spills outside its tinted background. Each inline
element becomes its own `wrap="none"` text box whose measured width is too narrow.

**Note for the maintainer:** the workaround for C2 (wrapping bare text nodes in
`<span>`) makes this *worse*, because it converts one mixed-content element into
several sibling runs. C2 and M1 should be fixed together: per-fragment runs are only
safe once inline fragments on the same line are composed into a single paragraph.

**Recommended fix.** Group runs sharing a line box into one `<a:p>` with multiple
`<a:r>` children, rather than one text box per run. This is the correct model for
inline formatting and fixes C2 and M1 simultaneously.

### M2. Content overflows the 13.333in page

**Status: reported.** Text boxes measured out to 14.98in and are clipped at the page
edge. Likely follows from M1's undermeasured widths plus `wrap="none"`.

**Recommended fix.** Clamp emitted geometry to the slide box and `warn` when a run's
right edge exceeds it — an overflow is always a bug, never intent.

### M3. Images are not exported for some decks

**Status: verified.** `ppt/media/` contains 1 file for one deck and **0** for another
that references the same logo assets. Locally-referenced `<img>` (SVG logos) do not
reliably reach the package.

**Recommended fix.** Confirm handling of `.svg` `<img>` sources specifically — a
raster pipeline that assumes PNG/JPEG will silently skip SVG. Rasterise SVG images at
export resolution, and `warn` per `<img>` that is not embedded.

### M4. List items export right-aligned

**Status: reported.** `algn="r"` inside boxes far wider than needed, so bullets render
centred/ragged and long lines break out to the left of the content margin.

**Recommended fix.** Derive alignment from computed `text-align` and default to `l`;
never infer alignment from box geometry.

### M5. Deck chrome outside `.slide` is not captured

**Status: verified.** Persistent footers (logo + stamp) that are siblings of the slide
sections render on every slide in the browser but appear on none in the PPTX, because
only the `.slide` subtree is captured.

**Recommended fix.** Document this explicitly in the input contract — "anything
outside a `.slide` is not exported" — and consider a `data-chrome` opt-in that stamps
an element onto every slide. Callers currently have to duplicate the node into each
slide themselves.

---

## Contract and developer-experience issues

These cost more time than several of the defects above.

### D1. The inline-script allowlist is hardcoded to the sample deck

`src/validate/deck-contract.ts:isAllowedDeckScript` admits a script only if it
contains the literal `getElementById('in-queue')`, or both `querySelectorAll('.slide')`
and `location.hash`. Every other inline script is **silently removed**.

Consequence for real decks: none of the nine decks' calculator scripts matched, so
every interactive slide exported in its pre-script state — empty bars, empty
`<output>`s, `-` placeholders — with no warning and exit `0`.

**Recommended fix.** At minimum, `warn` for every script dropped, with a count in the
summary. Better: replace the string-matching allowlist with an explicit opt-in
(`--allow-inline-scripts`, or a `data-html2pptx-run` attribute). Matching on the
sample deck's variable names does not generalise beyond the fixture.

### D2. `waitForCalculatorDefaults` is fixture-specific and costs 30s per slide

`src/browser/export-prep.ts:65` triggers whenever `#in-queue` exists **anywhere in the
document** — which, for a deck where all slides share one DOM, means *every* slide —
and then waits for `#out-queue`, `#val-manual`, `#val-agent` to be non-empty. Decks
that expose those figures under different ids can never satisfy it.

Measured impact: a 16-slide deck took **500s**, versus **9s** once the condition could
be met. A 94-slide deck took 462s. The wait also silently gives up and captures the
slide in an unsettled state.

**Recommended fix.** Scope the check to the current slide, make the selectors
configurable (or infer "interactive" from `<input>`/`<output>` presence generally),
and treat expiry as a hard error rather than `continuing` — capturing a known-unsettled
slide is exactly the silent-corruption pattern.

### D3. Slide navigation contract is undocumented and off-by-one against reveal.js

`slide-nav.ts` navigates with a **1-based** `#/n` hash and waits for `.slide.current`.
reveal.js — the most common source format for deck-shaped HTML — uses a **0-based**
hash and marks the active section `present`. The two are similar enough to look
compatible and fail confusingly: the only symptom is a 15s `waitForFunction` timeout.

**Recommended fix.** State the hash base and the required `current` class in
`docs/input-contract.md`, and on timeout emit a diagnostic that reports what *was*
found (`N .slide elements, none with .current`) instead of a bare Playwright timeout.

### D4. Speaker notes are not exported

Notes present on nearly every source slide do not reach the PPTX. PPTX supports
`notesSlide` natively, and for these decks the notes are the majority of the authored
content.

**Recommended fix.** Map a configurable selector (default `aside.notes`) into
`notesSlide`. Worth doing — it turns the export from "slides" into "the deck".

### D5. SVG `<animate>` is not allowlisted

Correct behaviour, and worth documenting rather than changing: stripping SMIL yields a
deterministic frame at each element's base attribute values. Allowlisting it would
make capture nondeterministic — the same slide would export differently per run,
depending on where each animation happened to be. Document under "Unsupported".

---

## Cross-cutting recommendation

Every critical finding here is a **silent** failure: exit `0`, a well-formed PPTX, and
missing or invisible content. The single highest-value change is not any individual
fix — it is making loss observable:

1. Count what was dropped (table cells, scripts, images, un-rasterised SVG) and report
   it in the summary; exit non-zero past a threshold.
2. Add a contrast/visibility assertion to `diff`, so "renders as a blank white page"
   cannot pass.
3. Treat every "timed out; continuing" path as a failure by default.

`diff` is the natural home for 2 and 3, and would have caught C1, C3 and C4 before
any of this reached a reviewer.

---

## What this review did not check

- Native-mapper output beyond tables and SVG (gradients, shadows, sliders, timelines).
- Font embedding and substitution behaviour in PowerPoint proper — all rendering
  checks went through LibreOffice, which may differ.
- Editability of the result: whether the exported text boxes are practical to edit,
  as opposed to merely present.
- Decks outside this set; all nine share one theme and one authoring style, so
  theme-specific behaviour cannot be separated from general behaviour here.
- Any claim marked "reported" above was not independently reproduced.
