# Architecture & reliability — 2026-06-18

Follow-on from [improvements-2026-06-18.md](./improvements-2026-06-18.md). Codebase analysis of the conversion pipeline plus external research on document-generation reliability, visual oracles, subprocess hygiene, and observability. Focus: **quality + reliability gaps remaining after Week 1–2 hardening**.

**Branch context:** `feat/html-to-pptx-cli` · sample-deck fixture: **1/27 slides pass** at 0.01 diff threshold ([analysis-visual-diff.md](./analysis-visual-diff.md)).

**Stack constraint:** Augment **OpenXmlSdkTs + Playwright** — do not switch to pptxgenjs, Puppeteer, or non-browser renderers.

---

## 1. Current state summary

### Pipeline (unchanged shape)

```
validateDeckContract (Cheerio + css-tree)
  → BrowserSession.launch + file sandbox
  → per slide: navigate → export-prep → injectKnownContent
  → convertSlide: discover → decompose → native mappers + per-layer diff → raster fallback → text
  → writePackage → validatePptxOutput (OPC + XSD)
  → optional runFullSlideDiff (--check)
```

Key files: `src/convert/pipeline.ts`, `src/compositor/assemble.ts`, `src/diff/per-layer.ts`, `src/diff/full-slide.ts`, `src/browser/context.ts`, `src/pptx/validate-output.ts`.

### Week 1–2 improvements (landed)

| Area | What shipped | Where |
|------|--------------|-------|
| CI | typecheck + `test:unit` + XSD on template | `.github/workflows/ci.yml` |
| Logging | pino + `--json-logs`, slide/layer/duration fields | `src/logging/logger.ts`, `pipeline.ts` |
| Browser | `StageCapture` (one `#stage` PNG per slide), `channel: 'chromium'`, proactive recycle every 10 slides, `serviceWorkers: 'block'`, network blocked by default | `src/browser/capture.ts`, `context.ts`, `pipeline.ts` |
| Export prep | 30s timeouts on `document.fonts.ready` and calculator defaults | `src/browser/export-prep.ts` |
| PNG | Sharp crop/scale replaces pngjs on hot path | `src/png/process.ts`, `per-layer.ts` |
| Diff cache | cacache keyed by fragment hash + bounds | `src/cache/layer-diff-cache.ts` |
| Contract | css-tree parses linked CSS for `url()` / `@import` | `src/validate/deck-contract.ts` |
| Output | `@xarsh/ooxml-validator` XSD in validation chain | `src/pptx/validate-output.ts` |
| Retries | `withSlideRetry` on convert **and** full-slide diff capture | `pipeline.ts`, `full-slide.ts` |

### Remaining gaps (post-hardening)

**Reliability**

- **All-or-nothing conversion** — slide 26 failure discards 25 slides of work; no checkpoint/resume (`pipeline.ts` sequential loop, single `PmlPackage`).
- **Subprocess orphans** — `withTimeout` in `per-layer.ts` abandons hung LO/GS work but does not kill process trees; `execFileAsync` timeouts in `pptx-to-png.ts` leave the same risk ([LibreOffice bug 117523](https://bugs.documentfoundation.org/show_bug.cgi?id=117523)).
- **Hand-rolled resilience** — retry/backoff duplicated in `withSlideRetry`; no circuit breaker for repeated LO failures; no bulkhead isolation between browser and subprocess pools.
- **No failure artifacts** — Playwright trace not captured on slide failure; no structured `error.type` taxonomy for exit-code analytics.

**Quality (sample-deck gate still red)**

- **Text fidelity** — one text box per leaf, single `a:r` run; no font embedding; measured `textAlign` not written to OOXML ([analysis-text-fidelity.md](./analysis-text-fidelity.md)).
- **Compositor coverage** — uncatalogued components (`.findings-recs`, `.takeaway`, matrix highlights) force raster or empty native shapes ([analysis-compositor-layers.md](./analysis-compositor-layers.md)).
- **Per-layer diff cost** — each native candidate still spawns throwaway PPTX + full LO→PDF→GS pipeline (cached via cacache, but cold path dominates gradient-heavy slides).
- **Oracle mismatch** — full-slide diff still uses pngjs + pixelmatch; LO render ≠ PowerPoint render; no tiered oracle (fast LO → PowerPoint-native golden).

**CI / determinism**

- Unit CI does not exercise browser/integration paths; visual-diff workflow is separate and environment-sensitive.
- `CI_CHROMIUM_ARGS` sets `--disable-gpu` and `--force-color-profile=srgb` but omits font-stabilization flags; no Playwright Docker baseline for screenshot oracles ([Playwright #20097](https://github.com/microsoft/playwright/issues/20097)).
- Default browser channel remains headless-shell unless `--browser-channel chromium` is passed.

**Security / input**

- No server-side HTML sanitization before Chromium load; sandbox is route-based only (`context.ts`).

---

## 2. Top 10 architecture improvements

### 1. Slide checkpoint / resume

| | |
|---|---|
| **Problem** | Long decks fail late; all prior slide work is lost. Operator must re-run from slide 1. |
| **Approach** | After each successful slide, persist `{ slideIndex, slidePartXml, relState, workDir artifacts }` to a versioned checkpoint file (JSON + sidecar blobs). On restart, open partial package or merge completed slide parts into a fresh template. Idempotent slide writes keyed by `(inputHash, slideIndex)`. |
| **Precedent** | [Document extraction production patterns](https://artefactory-uk.github.io/document-extraction-tools/guides/production-patterns/) (checkpoint after unit of work); [AWS agent checkpointing BP](https://docs.aws.amazon.com/wellarchitected/latest/agentic-ai-lens/agentrel03-bp03.html); [AgentCenter checkpoint guide](https://www.agentcenter.cloud/blogs/how-to-checkpoint-ai-agent-progress) |
| **Effort** | High (3–5 days) |
| **Risk** | Package merge complexity; relationship ID collisions if not carefully sequenced |

### 2. Subprocess tree termination for LO / GS

| | |
|---|---|
| **Problem** | Per-layer diff timeout and `execFile` timeout return without killing `soffice.bin` / `gs` children → zombie accumulation in CI and long batch runs. |
| **Approach** | Wrap subprocess spawns in a `ManagedSubprocess` helper: track PID, on timeout call `tree-kill` (SIGKILL), reap with `{ detached: false }`. Optionally run LO in a persistent pool with `maxTasksPerProcess` + tree kill on recycle ([jodconverter #439](https://github.com/jodconverter/jodconverter/issues/439)). |
| **Precedent** | [node-tree-kill](https://github.com/pkrumins/node-tree-kill); [LibreOffice bug 117523](https://bugs.documentfoundation.org/show_bug.cgi?id=117523); Docker `--init` for PID 1 reaping |
| **Effort** | Medium (1–2 days) |
| **Risk** | Platform differences (Windows `taskkill /T`); overly aggressive kill may corrupt in-flight PDF |

### 3. Composable resilience policies (cockatiel)

| | |
|---|---|
| **Problem** | `withSlideRetry`, per-layer `withTimeout`, and subprocess retries are ad hoc; no circuit breaker when LO is unhealthy; retry storms amplify load. |
| **Approach** | Replace hand-rolled retry with `cockatiel` policies: `wrap(retry, circuitBreaker, timeout)` around browser navigation, LO render, and full-slide capture. Classify errors into transient vs permanent before policy selection. Share one LO circuit breaker instance across per-layer calls. |
| **Precedent** | [cockatiel](https://github.com/connor4312/cockatiel) — wrap retry outside breaker; [issue #36](https://github.com/connor4312/cockatiel/issues/36) |
| **Effort** | Medium (2–3 days) |
| **Risk** | Over-tuned breaker opens too early on legitimately slow slides |

### 4. Tiered visual oracles + skip diff for deterministic mappers

| | |
|---|---|
| **Problem** | Every native candidate pays LO render cost; LO oracle ≠ PowerPoint truth; 26/27 slides fail visual gate. |
| **Approach** | (a) Maintain an allowlist of mappers with deterministic OOXML (`solid-rect`, simple gradients) → skip per-layer diff. (b) Batch throwaway slides into one multi-slide PPTX per diff round-trip. (c) Long-term: spike [node-pptx-png](https://github.com/sdruckerfig/node-pptx-png) or [pptx-renderer](https://github.com/aiden0z/pptx-renderer) patterns for faster oracle tier. |
| **Precedent** | [html-to-pdf visual gate](https://github.com/Saad5400/html-to-pdf) (≥98% similarity battery); improvements doc §3 pptx-renderer eval |
| **Effort** | Medium (3–4 days) |
| **Risk** | Skipping diff on wrong mapper class ships silent regressions — gate with unit tests per mapper |

### 5. Rich text + font embedding

| | |
|---|---|
| **Problem** | Single-run text boxes cause ghosting in diff PNGs; IBM Plex / Carbon fonts not embedded → PowerPoint substitutes Arial. |
| **Approach** | Port [dom-to-pptx](https://github.com/victortassinari/dom-to-pptx) patterns: multi-`a:r` runs with per-span `rPr`, `a:pPr@algn`, font table + embedded font parts. Pre-validate bundled fonts offline with fontkit; optionally inline `@font-face` as base64 before capture. |
| **Precedent** | [Open-XML-SDK #1791](https://github.com/dotnet/Open-XML-SDK/issues/1791) (app must parse styles, not HTML); [dom-to-pptx USAGE](https://github.com/atharva9167j/dom-to-pptx/blob/master/USAGE.md) |
| **Effort** | Medium–High (4–6 days) |
| **Risk** | ODTTF obfuscation complexity ([Open-XML-SDK #1662](https://github.com/dotnet/Open-XML-SDK/issues/1662)); file size growth |

### 6. Component meta enrichment + registry expansion

| | |
|---|---|
| **Problem** | Cards, timeline nodes, takeaway bars discovered with empty `meta` → mappers rasterize entire subtrees; uncatalogued selectors on slides 7–20 drive 3–9% diffs. |
| **Approach** | Browser-side evaluate pass populates `spec.meta.{cards,nodes,bars}` before `mapComponent`. Register `.findings-recs`, `.takeaway`, `.before-after`, matrix `mat-hit` highlighting in registry. |
| **Precedent** | [analysis-compositor-layers.md](./analysis-compositor-layers.md) P0 fixes |
| **Effort** | Medium (3–5 days) |
| **Risk** | Scope creep per component type — prioritize sample-deck P0 selectors first |

### 7. Playwright tracing + failure classification

| | |
|---|---|
| **Problem** | Transient failures logged as strings; post-mortem requires reproducing full deck locally. |
| **Approach** | On slide failure (after retries exhausted), write `trace.zip` via `context.tracing.start/stop`. Add `error.type` enum aligned with [OpenTelemetry semconv](https://opentelemetry.io/docs/specs/semconv/general/recording-errors/) (`browser.timeout`, `subprocess.libreoffice`, `contract.asset`, `diff.threshold`, `ooxml.schema`). Emit counters/histograms via pino hooks or lightweight OTel SDK (optional `--otel-endpoint`). |
| **Precedent** | [Playwright trace viewer](https://playwright.dev/docs/trace-viewer); [OTel recording errors](https://opentelemetry.io/docs/specs/semconv/general/recording-errors/) |
| **Effort** | Low–Medium (1–2 days tracing; +2 days OTel) |
| **Risk** | Trace artifacts are large — only on failure, respect `--keep` |

### 8. CI browser determinism container

| | |
|---|---|
| **Problem** | macOS vs Linux font subpixel drift; headless-shell vs full Chrome behavioral gap; visual-diff CI flaky across hosts. |
| **Approach** | Run browser capture + visual-diff in `mcr.microsoft.com/playwright` Docker image. Default `--browser-channel chromium` in CI. Add stabilization args: `--font-render-hinting=none`, `--disable-font-subpixel-positioning`, `--disable-lcd-text`, `--disable-skia-runtime-opts`. Commit baselines generated inside container. |
| **Precedent** | [Playwright visual regression 2026 guide](https://qaskills.sh/blog/playwright-visual-regression-testing-guide); [Currents.dev headless vs headed](https://currents.dev/posts/when-tests-should-run-headless-vs-headed-in-playwright); [Playwright #20097](https://github.com/microsoft/playwright/issues/20097) |
| **Effort** | Medium (2–3 days) |
| **Risk** | Docker adds CI complexity; LO/GS must be installed in same image for `--check` |

### 9. Parallel LO render pool

| | |
|---|---|
| **Problem** | Per-layer and full-slide diff are sequential; LO conversion dominates wall time on complex slides. |
| **Approach** | Worker pool (N=2–4) with queue for `renderPptxToPngs` calls; bulkhead limits concurrent LO processes. Content-addressed dedup via existing cacache layer. Evaluate pure-Node [node-pptx-png](https://github.com/sdruckerfig/node-pptx-png) as pool backend. |
| **Precedent** | [PDF generation architecture](https://codelit.io/blog/pdf-generation-system-design) (worker pool + queue); improvements doc parallelization tiers |
| **Effort** | Medium–High (3–5 days) |
| **Risk** | LO concurrency bugs; memory pressure on CI runners |

### 10. Static input sanitization (defense in depth)

| | |
|---|---|
| **Problem** | Untrusted HTML runs in Chromium with route sandbox only; XSS / SSRF via crafted `file://` edge cases. |
| **Approach** | Phase 1 static pass: [sanitize-html](https://github.com/apostrophecms/sanitize-html) strip scripts/event handlers before browser load. Keep Playwright as fidelity source; reject remote URLs at contract validation. |
| **Precedent** | [AI Content to PDF security guide](https://www.mydevtoolhub.com/blog/ai-content-to-pdf); improvements doc hybrid model |
| **Effort** | Low (1 day) |
| **Risk** | Over-sanitization breaks legitimate deck JS (calculator slide) — allowlist deck scripts |

---

## 3. Quick wins vs strategic bets

| Change | Category | Effort | Impact |
|--------|----------|--------|--------|
| Subprocess tree-kill on timeout | Quick win | Low | Stops CI zombie accumulation |
| Playwright trace on slide failure | Quick win | Low | Faster post-mortem |
| Default `--browser-channel chromium` in CI | Quick win | Low | Reduces headless-shell font drift |
| Font stabilization Chromium args | Quick win | Low | Tighter screenshot oracle |
| `error.type` on exit paths | Quick win | Low | Enables failure dashboards |
| Skip diff for allowlisted deterministic mappers | Quick win | Medium | Cuts LO calls 30–50% on simple slides |
| sanitize-html before browser | Quick win | Low | Closes XSS gap |
| cockatiel policy wrapper | Strategic bet | Medium | Unified resilience |
| Rich text + font embedding | Strategic bet | Medium–High | Fixes systematic text ghosting |
| Component meta + registry P0 | Strategic bet | Medium | Fixes slides 7–20 class of failures |
| Checkpoint/resume | Strategic bet | High | Multi-slide production reliability |
| Parallel LO pool + node-pptx-png spike | Strategic bet | High | Throughput for diff-heavy decks |
| OTel metrics export | Strategic bet | Medium | Production observability |
| Docker CI baseline for visual gate | Strategic bet | Medium | Deterministic oracles |

---

## 4. Anti-patterns to avoid

| Anti-pattern | Why it fails here |
|--------------|-------------------|
| **Switch to pptxgenjs / python-pptx** | Loses gradient, shadow, and table fidelity OpenXmlSdkTs already provides |
| **Replace Playwright with static layout (Satori, Yoga)** | No grid/flex fidelity, no JS-driven calculator defaults, no pseudo-elements |
| **Pixel-perfect diff across macOS/Linux without container baseline** | Font subpixel drift guaranteed ([Playwright #20097](https://github.com/microsoft/playwright/issues/20097)) |
| **Retry without circuit breaker on LO** | Retry storms when `soffice` is wedged; amplifies zombie processes |
| **Kill only parent PID on subprocess timeout** | LO spawns `soffice.bin`, GPG children that become zombies ([bug 117523](https://bugs.documentfoundation.org/show_bug.cgi?id=117523)) |
| **Checkpoint before slide completes** | Resume skips failed slide or duplicates partial OOXML ([AgentCenter](https://www.agentcenter.cloud/blogs/how-to-checkpoint-ai-agent-progress)) |
| **Full-deck raster fallback as default** | Destroys editability — violates input contract text requirement |
| **Embedding HTML in OOXML text** | PowerPoint renders tags literally ([Open-XML-SDK #1791](https://github.com/dotnet/Open-XML-SDK/issues/1791)) |
| **Unbounded `--keep` in CI** | Trace/cache/artifact disk exhaustion |
| **Parallelizing slide conversion without phased assembly** | Relationship allocator + shape ID sequencing require ordered package mutation |

---

## 5. Suggested implementation order (4–6 weeks)

### Week 3 — subprocess + observability

1. `ManagedSubprocess` with tree-kill for LO/GS (`src/render/pptx-to-png.ts`, `per-layer.ts`)
2. Playwright trace capture on final slide retry failure
3. `error.type` enum on all exit paths + pino fields
4. Font stabilization args in `CI_CHROMIUM_ARGS`; default `chromium` channel in CI workflows

### Week 4 — resilience + diff efficiency

5. cockatiel policies wrapping browser + LO calls (shared LO breaker)
6. Deterministic mapper allowlist → skip per-layer diff
7. Batch throwaway slides for multi-layer diff round-trips
8. sanitize-html in `validateDeckContract` (allowlist calculator scripts)

### Week 5 — quality (sample-deck gate)

9. Component meta enrichment (cards, nodes, bars) + P0 registry entries
10. Multi-`a:r` text runs + `a:pPr@algn` (dom-to-pptx patterns)
11. Font embedding spike for IBM Plex bundled fonts

### Week 6 — production scale

12. Slide checkpoint/resume (`--checkpoint-dir`, `--resume`)
13. Parallel LO render pool (or node-pptx-png evaluation)
14. Docker-based visual-diff CI job with committed baselines
15. Optional OTel metrics (`convert.slide.duration_ms`, `diff.layer.outcome`, `error.type` counter)

**Success criteria for Week 5–6:** sample-deck diff gate ≥15/27 pass at 0.01 threshold; re-run after slide 20 failure resumes from slide 21; zero zombie `soffice.bin` after 100-slide stress test.

---

## Sources

### Codebase

- `src/convert/pipeline.ts` — deck loop, `withSlideRetry`, proactive recycle
- `src/compositor/assemble.ts` — layer decompose, native/raster/text assembly
- `src/diff/per-layer.ts` — per-layer LO oracle, cacache, `withTimeout`
- `src/diff/full-slide.ts` — full-slide pixelmatch gate
- `src/browser/context.ts` — sandbox, CI args, service worker block
- `src/pptx/validate-output.ts` — OPC + XSD validation
- [improvements-2026-06-18.md](./improvements-2026-06-18.md) — Week 1–2 plan (mostly landed)
- [analysis-visual-diff.md](./analysis-visual-diff.md) — 1/27 pass baseline
- [analysis-compositor-layers.md](./analysis-compositor-layers.md) — P0 compositor gaps
- [analysis-text-fidelity.md](./analysis-text-fidelity.md) — text ghosting root cause

### External

- [cockatiel](https://github.com/connor4312/cockatiel) — retry / breaker / timeout composition
- [node-tree-kill](https://github.com/pkrumins/node-tree-kill) — subprocess tree termination
- [LibreOffice bug 117523](https://bugs.documentfoundation.org/show_bug.cgi?id=117523) — zombie soffice.bin
- [jodconverter #439](https://github.com/jodconverter/jodconverter/issues/439) — LO process tree kill
- [dom-to-pptx](https://github.com/victortassinari/dom-to-pptx) — rich text + font embedding prior art
- [Open-XML-SDK #1791](https://github.com/dotnet/Open-XML-SDK/issues/1791) — no HTML in PPTX text
- [Playwright trace viewer](https://playwright.dev/docs/trace-viewer)
- [Playwright #20097](https://github.com/microsoft/playwright/issues/20097) — cross-host font drift
- [Playwright visual regression guide (2026)](https://qaskills.sh/blog/playwright-visual-regression-testing-guide)
- [Currents.dev — headless vs headed (Feb 2026)](https://currents.dev/posts/when-tests-should-run-headless-vs-headed-in-playwright)
- [Document extraction production patterns](https://artefactory-uk.github.io/document-extraction-tools/guides/production-patterns/) — checkpoint/resume
- [OpenTelemetry recording errors](https://opentelemetry.io/docs/specs/semconv/general/recording-errors/)
- [html-to-pdf (Saad5400)](https://github.com/Saad5400/html-to-pdf) — visual gate + render budget pattern
- [node-pptx-png](https://github.com/sdruckerfig/node-pptx-png) — pure-Node PPTX render spike

Research conducted 2026-06-18.
