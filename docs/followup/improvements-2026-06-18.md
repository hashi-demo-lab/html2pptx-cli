# Reliability & performance improvements — 2026-06-18

Five parallel reviews of the current `html2pptx-cli` implementation, each combining codebase analysis with external tool/library research. This document consolidates actionable recommendations across architecture, browser rendering, PPTX generation, HTML/CSS parsing, and testing/DX.

**Branch context:** `feat/html-to-pptx-cli` · sample-deck fixture: 1/27 slides pass at 0.01 diff threshold.

---

## Executive summary

The pipeline is architecturally sound: OpenXmlSdkTs for native OOXML, Playwright for layout truth, per-layer diff gating with raster fallback, slide retries, and file sandboxing. The main opportunities cluster into four themes:

1. **Performance bottlenecks** — full-stage screenshots per layer clip, per-layer LibreOffice diff renders, sequential slide loop, no caching.
2. **Fidelity gaps** — single-run text boxes, no font embedding, incomplete CSS parsing, headless-shell rendering differences.
3. **Reliability hardening** — unbounded export-prep waits, no network lockdown, all-or-nothing deck failure, unstructured logging.
4. **CI/DX gaps** — only visual-diff workflow in CI; no unit/typecheck gate; no benchmarks.

**Do not switch** away from OpenXmlSdkTs or Playwright. **Augment** with validation tools, Sharp, structured logging, static pre-validation, and targeted caching.

---

## Cross-cutting quick wins (prioritized)

| Priority | Change | Area | Effort |
|----------|--------|------|--------|
| P0 | Cache one `#stage` screenshot per slide; crop in Node for all layer clips | Browser | Low–Medium |
| P0 | Add `channel: 'chromium'` (configurable) for full Chrome headless fidelity | Browser | Low |
| P0 | Wire **Sharp** (already a dep) for PNG crop/scale instead of pngjs | Browser, PPTX | Low |
| P0 | Add timeouts to `waitForCalculatorDefaults` and `document.fonts.ready` | Architecture | Low |
| P0 | Add `.github/workflows/ci.yml` — typecheck + `test:unit` on every PR | Testing | Low |
| P1 | Per-layer diff cache keyed by fragment hash + bounds (`cacache`) | Performance | Low–Medium |
| P1 | Add `@xarsh/ooxml-validator` for XSD validation in CI | PPTX | Low |
| P1 | Structured logging via **pino** with slide/layer/duration fields | Architecture | Low |
| P1 | Parse linked CSS in `validateAssetRefs` via **css-tree** | HTML/CSS | Low–Medium |
| P1 | Reuse `withSlideRetry` in diff path (`full-slide.ts`) | Architecture | Low |
| P1 | Proactive context recycle every N slides (not only on failure) | Browser | Low |
| P2 | Port dom-to-pptx text patterns: multi-`a:r` runs, `a:pPr@algn`, font mapping | PPTX | Medium |
| P2 | Skip per-layer diff for deterministic mappers; batch LO renders | PPTX | Medium |
| P2 | Spike **node-pptx-png** as LibreOffice alternative for diff renders | Testing | Medium–High |
| P2 | Checkpoint/resume for multi-slide decks | Architecture | High |

---

## 1. Architecture & reliability

**Review:** [architecture & reliability](ec006670-a003-42fa-8115-f016db4338e9)

### Strengths today

- Structured exit codes (`src/cli/exit-codes.ts`)
- Slide retries with browser recycle (`withSlideRetry` in `src/convert/pipeline.ts`)
- Layer degradation: native mapper → per-layer diff → raster fallback
- File sandbox via `page.route()` blocking out-of-dir `file://` requests
- Output validation: OPC integrity, relationships, reopen

### Key gaps

- **All-or-nothing conversion** — slide 26 failure loses 25 slides of work; no checkpoint/resume
- **Unbounded export prep** — `waitForCalculatorDefaults()` has no timeout
- **Diff path lacks retry** — convert survives transient Playwright failures that `--check` does not
- **Subprocess orphans** — per-layer diff timeout does not kill `soffice`/`gs`
- **Incomplete sandbox** — `http://`/`https://` allowed; no `serviceWorkers: 'block'`
- **Unstructured logging** — ~40 ad-hoc `console.*` calls; no timing metrics or trace capture

### Recommended tools

| Tool | URL | Why | Effort |
|------|-----|-----|--------|
| pino | https://github.com/pinojs/pino | Structured JSON logs with correlation fields | Low |
| cockatiel | https://github.com/connor4312/cockatiel | Composable retry/timeout/circuit-breaker policies | Medium |
| opossum | https://github.com/nodeshift/opossum | Circuit breaker for LibreOffice subprocess | Medium |
| Playwright tracing | https://playwright.dev/docs/trace-viewer | Post-mortem `trace.zip` on failure | Low |

---

## 2. Browser & rendering stack

**Review:** [browser/rendering stack](6c1a93d9-2cda-4967-80cb-08d46ecf0aaf)

### Current approach

- Single Chromium instance, one context/page for entire deck (1280×720 viewport)
- Default **headless-shell** binary (no `channel: 'chromium'`)
- Hash-routed slide navigation; `document.fonts.ready` gate; export-prep CSS injection
- **`screenshotClip()` always captures full 1280×720 stage**, then crops in Node with pngjs — dominant cost (20–40+ captures per complex slide)

### Key bottlenecks

| Bottleneck | Impact |
|------------|--------|
| Full-stage screenshot per layer clip | 10 layers ≈ 10× PNG encode/decode/crop |
| Default headless-shell | Subpixel/font/GPU differences vs full Chrome |
| Single long-lived page | Memory/metadata accumulation over 27+ slides |
| No Docker CI args | Missing `--disable-dev-shm-usage` |
| pngjs sync crop/scale | Blocks event loop |

### Recommended tools

| Tool | URL | Why | Effort |
|------|-----|-----|--------|
| `channel: 'chromium'` | Playwright v1.49+ | Full Chrome headless; fixes font/GPU gaps | Low |
| sharp | https://sharp.pixelplumbing.com/ | Replace pngjs crop/scale (already in deps) | Low |
| fontkit | https://github.com/kittl/fontkit | Pre-validate bundled fonts offline | Medium |
| async-html-inline | https://www.npmjs.com/package/async-html-inline | Base64 font inlining; eliminate file:// fetch latency | Medium |

**Not recommended:** Puppeteer (slower warm path), non-browser renderers (WeasyPrint, Forme — no JS/CSS fidelity), managed screenshot APIs (lose DOM inspection).

---

## 3. PPTX generation pipeline

**Review:** [PPTX pipeline](468b7470-6fdd-4608-b273-2630232fe7ed)

### Current approach

Production uses **OpenXmlSdkTs** (not pptxgenjs). Flow: validate → Playwright measure → component discovery → layer decompose → per-layer diff gate → text emission → package write → OPC validation.

### Key fidelity gaps

| Gap | Impact |
|-----|--------|
| One text box per leaf, single `a:r` run | No inline bold/italic/color spans |
| `wrap="none"` | PowerPoint won't reflow; font drift causes clipping |
| No font embedding | IBM Carbon/custom web fonts won't match browser |
| `textAlign` measured but not written to OOXML | Misalignment in PPT |
| All PNG embeds at 2× scale, no dedup | Large file sizes |
| Per-layer LO diff | Dominates conversion time on gradient-heavy slides |

### Recommended tools

| Tool | URL | Why | Effort |
|------|-----|-----|--------|
| OpenXmlSdkTs (keep) | https://ericwhitedev.github.io/OpenXmlSdkTs/ | Core; enables gradients/shadows pptxgenjs can't | — |
| @xarsh/ooxml-validator | https://github.com/xarsh/ooxml-validator | Zero-dep XSD validation for CI | Low |
| sharp (wire up) | https://sharp.pixelplumbing.com/ | Resize to EMU, JPEG for photos, content-hash dedup | Low |
| dom-to-pptx (patterns) | https://github.com/victortassinari/dom-to-pptx | Rich text, font embedding prior art | Medium |
| pptx-renderer eval patterns | https://github.com/aiden0z/pptx-renderer | Tiered oracles: LO fast → PowerPoint-native golden | Medium |

**Do not switch** to pptxgenjs, python-pptx, or officegen. **Augment** OpenXmlSdkTs with validation, Sharp, and dom-to-pptx text patterns.

---

## 4. HTML/CSS parsing layer

**Review:** [HTML/CSS parsing](e53c63a1-bd1d-49be-94af-8d5dfc4880e3)

### Current approach

- **Browser-first:** all layout/CSS from Playwright `getComputedStyle()` + `getBoundingClientRect()`
- **Static-parse for contract only:** Cheerio validates `#stage`, `.slide`, asset refs
- **Custom regex parsers** for post-layout CSS strings (gradients, shadows, colors — px/rgb only)
- No jsdom, happy-dom, or static layout engine in conversion path

### Key gaps

| Gap | Impact |
|-----|--------|
| Stage dims validated via regex, not computed | External CSS / `rem`/`vw` passes validation but misaligns |
| Linked CSS files not scanned for `url()` | Broken refs discovered only at browser load |
| No HTML sanitization | Untrusted input runs in Chromium unsandboxed |
| Three slide-count methods can diverge | Cheerio, regex, browser index |
| Pseudo-element text mostly invisible | Only `.hero-pillars::before` injected |

### Recommended hybrid model

```
Phase 1: Static (Cheerio + css-tree + sanitize-html)
  → structure, assets, linked CSS urls, XSS strip
Phase 2: Browser (Playwright) — keep for fidelity
  → computed styles, flex/grid, fonts, pseudo-elements, JS defaults
Phase 3: Export (unchanged)
  → native mappers + selective raster + text runs
```

### Recommended tools

| Tool | URL | Why | Effort |
|------|-----|-----|--------|
| css-tree | https://github.com/csstree/csstree | Parse linked CSS for `url()`, `@import` | Low–Medium |
| sanitize-html | https://github.com/apostrophecms/sanitize-html | Server-side XSS strip before browser load | Low |
| Lightning CSS | https://lightningcss.dev | Bundle/validate CSS, resolve `@import` | Low |

**Not recommended for main path:** Satori (flex only, no grid), Yoga (flex only), PureLayout/cssbox (full replacement — high effort, poor fit).

---

## 5. Performance, testing & DX

**Review:** [perf, testing, DX](c72a1597-0245-4b44-b111-84988c14a2c4)

### Current setup

- Build: plain `tsc` → `dist/` (no bundling)
- Tests: Vitest 3; `test:unit` excludes browser/integration via long exclude list
- CI: only `.github/workflows/visual-diff.yml` (no unit/typecheck gate)
- Conversion: fully sequential slide loop; no benchmarks or caching

### Key gaps

| Gap | Risk |
|-----|------|
| No unit/typecheck CI | Regressions merge without fast feedback |
| Integration tests not in CI | Mapper regressions on real sample-deck slides |
| No performance regression tests | Slowdowns undetected |
| No conversion cache | Repeated runs waste minutes |
| Visual gate is red (1/27 pass) | CI sample-deck gate likely fails today |

### Recommended tools

| Tool | URL | Why | Effort |
|------|-----|-----|--------|
| hyperfine | https://github.com/sharkdp/hyperfine | End-to-end CLI timing with JSON export | Low |
| Vitest bench | https://vitest.dev/guide/features | Microbench hot paths (already via Vitest) | Low |
| reg-cli | https://github.com/reg-viz/reg-cli | HTML reports over existing diff-artifacts PNGs | Low |
| node-pptx-png | https://github.com/sdruckerfig/node-pptx-png | Pure-Node PPTX→PNG; spike vs LibreOffice | Medium–High |
| cacache | https://www.npmjs.com/package/cacache | Content-addressable cache for per-layer renders | Medium |
| tsx | https://github.com/privatenumber/tsx | Faster dev iteration without rebuild | Low (dev) |

### Parallelization tiers

| Tier | Approach | Complexity |
|------|----------|------------|
| 1. Per-layer diff cache | Hash fragment + bounds → cache PNG | Low–Medium |
| 2. Parallel LO render pool | N worker processes for `renderPptxToPngs` | Medium |
| 3. Parallel full-slide diff | Batch browser capture, parallel renders | Medium |
| 4. Slide-parallel conversion | Phase A: parallel capture → Phase B: sequential assembly | High |

---

## Consolidated tool matrix

Tools appearing in multiple reviews, ranked by cross-cutting impact:

| Tool | Reviews | Primary benefit |
|------|---------|-----------------|
| **sharp** | Browser, PPTX | PNG crop/scale/compress; already a dependency |
| **pino** | Architecture | Structured logging for CI and debugging |
| **cacache** | Performance, PPTX | Cache per-layer diff renders |
| **css-tree** | HTML/CSS | Parse linked CSS for asset validation |
| **@xarsh/ooxml-validator** | PPTX | XSD validation in CI |
| **cockatiel** | Architecture | Replace hand-rolled retry/timeout |
| **hyperfine** | Testing | Baseline conversion benchmarks |
| **sanitize-html** | HTML/CSS | Untrusted input hardening |

---

## Suggested implementation order

### Week 1 — quick wins

1. Add CI workflow: typecheck + `test:unit`
2. Cache one stage screenshot per slide in `capture.ts`
3. Add `channel: 'chromium'` option in `context.ts`
4. Wire Sharp for PNG crop/scale
5. Add export-prep timeouts
6. Reuse `withSlideRetry` in diff path

### Week 2 — reliability

7. Structured logging via pino + `--json-logs` flag
8. `serviceWorkers: 'block'` + optional `--allow-network`
9. Per-layer diff cache via cacache
10. Parse linked CSS in asset validation
11. `@xarsh/ooxml-validator` in CI

### Week 3+ — fidelity & performance

12. Port dom-to-pptx text patterns (multi-run, alignment, font mapping)
13. Skip diff for deterministic mappers; batch LO renders
14. Proactive context recycle every N slides
15. Spike node-pptx-png vs LibreOffice
16. Checkpoint/resume for long decks

---

## Sources

Reviews conducted 2026-06-18 by five parallel agents. Key external references:

- [OpenXmlSdkTs](https://ericwhitedev.github.io/OpenXmlSdkTs/)
- [dom-to-pptx](https://github.com/victortassinari/dom-to-pptx)
- [Playwright trace viewer](https://playwright.dev/docs/trace-viewer)
- [cockatiel](https://github.com/connor4312/cockatiel)
- [sharp](https://sharp.pixelplumbing.com/)
- [css-tree](https://github.com/csstree/csstree)
- [hyperfine](https://github.com/sharkdp/hyperfine)
- [node-pptx-png](https://github.com/sdruckerfig/node-pptx-png)
- [pdf4.dev HTML-to-PDF benchmark 2026](https://pdf4.dev/blog/html-to-pdf-benchmark-2026)
- [Playwright #6319 — context memory](https://github.com/microsoft/playwright/issues/6319)
