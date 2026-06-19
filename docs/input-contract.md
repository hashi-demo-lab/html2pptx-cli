# Input contract

Deck-shaped HTML for `html2pptx convert` must follow this structure.

## Required structure

```html
<div id="stage" style="width:1280px;height:720px">
  <section class="slide" data-name="Slide title">…</section>
  <section class="slide" data-name="Next slide">…</section>
</div>
```

- `#stage` must be exactly **1280×720** CSS pixels (16:9).
- One or more `<section class="slide">` elements must live **inside** `#stage`.
- Slides are processed in document order; each maps to one PowerPoint slide (13.333" × 7.5").
- Optional `data-name` on each slide is used in diff reports and tests.

## Assets

- All `link`, `script`, and `img` references must resolve relative to the HTML file directory.
- No network resources at export time — bundle fonts and images locally.
- The vendored sample-deck fixture uses offline IBM Plex `@font-face` under `fixtures/sample-deck/fonts/`.

## Presentation chrome

The exporter hides `#progress`, `#counter`, and `#help` inside `#stage` and disables CSS animations before capture.

## Interactive slides

JavaScript-driven slides (e.g. calculator) are captured at **default control values** after layout settles. Interactive controls are not exported to PPTX.

## Text

All visible text must export as native, editable PowerPoint text boxes — never only inside raster backgrounds. CSS `text-transform: uppercase` is applied to exported content.

## Security constraints

Inline event handlers (`onclick`, `oninput`, `onmouseover`, and all other `on*` attributes) are **not permitted**. The sanitizer rejects input containing them and exits with code 1.

Inline `data:` URI images in `<img src="data:...">` are **permitted** and will be embedded in the exported PPTX.

## Unsupported (v1)

- Remote URLs as input
- Arbitrary HTML without the deck convention
- Live PPTX interactivity or slide transitions
