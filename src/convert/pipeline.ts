import fs from 'node:fs/promises';
import fsSync from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import type { PmlPackage, PmlPart } from 'openxmlsdkts';
import { BrowserSession, type BrowserSessionOptions } from '../browser/context.js';
import { prepareExportEnvironment } from '../browser/export-prep.js';
import { navigateToSlide } from '../browser/slide-nav.js';
import { convertSlide, type LayerDecision } from '../compositor/assemble.js';
import type { Layer } from '../compositor/layer.js';
import {
  boxOverlapFraction,
  normalizeEmittedAlign,
  type Box,
  type EffectiveAlign,
  type MeasureResult,
  type TextRun,
} from '../text/measure.js';
import { isExportableRun, resolveEmittedAlign } from '../text/textbox.js';
import { isTableCellRun } from '../text/table-text.js';
import { runFullSlideDiff } from '../diff/full-slide.js';
import { formatReportSummary, writeDiffReport } from '../diff/report.js';
import { RelationshipAllocator } from '../pptx/relationships.js';
import { addSlide, getFirstSlide, resetSpTree } from '../pptx/slide.js';
import { SpTreeBuilder } from '../pptx/sp-tree.js';
import { openTemplate, writePackage } from '../pptx/template.js';
import { validatePptxOutput } from '../pptx/validate-output.js';
import { injectKnownContent } from '../text/content-inject.js';
import { DeckContractError, validateDeckContract } from '../validate/deck-contract.js';
import { EXIT_CODES } from '../cli/exit-codes.js';
import type { ConvertOptions } from '../cli/convert-command.js';
import { isPermanentResilienceError } from '../cli/errors.js';
import {
  classifyError,
  classifyPptxValidationError,
  ERROR_TYPE,
  getLogger,
  logError,
} from '../logging/logger.js';
import { isRendererAvailable } from '../render/pptx-to-png.js';
import {
  SLIDE_MAX_RETRIES,
  SLIDE_RETRY_BACKOFF_MS,
  slideRetryPolicy,
} from '../resilience/policies.js';

export { SLIDE_MAX_RETRIES, SLIDE_RETRY_BACKOFF_MS } from '../resilience/policies.js';

/** Recycle browser context every N slides during long decks (0 disables). */
export const DEFAULT_CONTEXT_RECYCLE_INTERVAL = 10;

/**
 * Min fraction of a native text box's area that must sit over a rasterized layer
 * before it's flagged as a text-over-diagram overlap (Check B). Below this the
 * text is merely adjacent (e.g. a caption touching a chart edge).
 */
export const TEXT_OVER_DIAGRAM_MIN_OVERLAP = 0.3;
/** Cap reported run text length so the artifact stays compact. */
const TEXT_SNIPPET_MAX = 40;

/** A rasterized layer's bounds + id, used for the text-over-diagram check. */
export interface RasterBox {
  layerId: number;
  box: Box;
  /**
   * `idx` values (matching `TextRun.idx` / `data-html2pptx-measured`) of every
   * measured text run whose source DOM element is a DESCENDANT of this raster's
   * root element. These runs are part of the diagram (e.g. an `<svg class="radar">`'s
   * own `<text>` axis labels) and legitimately sit inside its bounding box, so
   * Check B must NOT flag them as external occlusion — only text from OUTSIDE the
   * diagram's subtree counts. Computed from the live DOM in `collectRasterBoxes`
   * via `rasterRoot.contains(textEl)`; omitted (treated as empty) in pure tests.
   */
  descendantRunIdx?: Set<number>;
}

export interface CenteringMismatch {
  slide: number;
  text: string;
  boxW: number;
  inkW: number;
  emittedAlign: string;
  effectiveAlign: string;
  /**
   * Source of the emitted alignment: `'freestanding'` runs go through the U4
   * text-box path (`resolveEmittedAlign`), so their `emittedAlign` is exactly
   * what the PPTX carries — a real output-fidelity defect. `'table-cell'` runs
   * are placed by the component mapper (graphicFrame/a:tbl), whose emitted cell
   * alignment is not `resolveEmittedAlign` and is tracked separately so the
   * headline count stays a faithful freestanding-output measure.
   */
  source: 'freestanding' | 'table-cell';
}

export interface DiagramOverlap {
  slide: number;
  text: string;
  overlapPct: number;
  layerId: number;
}

export interface TextFidelityReport {
  /** Freestanding-text-box mismatches only — the headline output-fidelity count. */
  centeringMismatches: CenteringMismatch[];
  /**
   * Table-cell runs whose emitted alignment disagrees with the painted ink.
   * Reported separately because the component mapper, not `resolveEmittedAlign`,
   * sets cell alignment, so these are not (yet) a freestanding-path defect.
   */
  tableCellMismatches: CenteringMismatch[];
  diagramOverlaps: DiagramOverlap[];
}

const snippet = (t: string): string =>
  t.length > TEXT_SNIPPET_MAX ? `${t.slice(0, TEXT_SNIPPET_MAX - 1)}…` : t;

/**
 * The alignment the converter actually EMITS for a run, normalized to
 * left/center/right. Freestanding runs go through the U4 text-box path, which
 * emits `resolveEmittedAlign(run)` (preferring the browser-painted
 * `effectiveAlign` over the raw CSS `align`). Table-cell runs are placed by the
 * component mapper, whose cell alignment is NOT `resolveEmittedAlign` — for those
 * we fall back to the run's computed CSS `align` (a conservative best-effort, only
 * used for the separately-tracked table-cell list).
 */
function emittedAlignFor(run: TextRun): EffectiveAlign {
  if (isTableCellRun(run)) return normalizeEmittedAlign(run.align);
  return normalizeEmittedAlign(resolveEmittedAlign(run));
}

/**
 * Check A — centering fidelity. Measures OUR OUTPUT: a run is a mismatch when the
 * alignment we actually EMIT (`emittedAlignFor`, the freestanding path's
 * `resolveEmittedAlign` result) disagrees with the alignment the browser paints
 * (`effectiveAlign`, derived from ink geometry). This catches runs the browser
 * centers/right-aligns in a wide box that we still render left-aligned — and,
 * crucially, does NOT flag runs the converter now correctly re-emits as
 * centered/right (the recent `resolveEmittedAlign` fix), because for those the
 * emitted align already equals `effectiveAlign`.
 *
 * Comparing against the EMITTED align (not the raw CSS `align`) is the whole
 * point: the previous version compared `effectiveAlign` vs the CSS-derived align,
 * a fixed property of the input HTML that never reflected what we wrote, so it
 * stayed constant regardless of converter fidelity.
 *
 * Freestanding mismatches (real output defects) go into `freestanding`; table-cell
 * mismatches — emitted by the component mapper, not this path — go into
 * `tableCell` so the headline count stays a faithful freestanding-output measure.
 */
export function findCenteringMismatches(
  slide: number,
  runs: TextRun[],
): { freestanding: CenteringMismatch[]; tableCell: CenteringMismatch[] } {
  const freestanding: CenteringMismatch[] = [];
  const tableCell: CenteringMismatch[] = [];
  for (const run of runs) {
    if (!run.effectiveAlign || run.inkW === undefined) continue;
    if (!isExportableRun(run)) continue;
    const emittedAlign = emittedAlignFor(run);
    if (run.effectiveAlign === emittedAlign) continue;
    // Skip the ambiguous "ink fills its box" case: when emitted is center/right
    // but the ink leaves no slack, effectiveAlign falls back to 'left' yet the
    // run renders identically under either align (a centered title that fills its
    // box). Only positive evidence of misplacement (effective center/right with
    // real slack, e.g. the timeline digits painted top-left) is a true mismatch.
    if (run.effectiveAlign === 'left' && emittedAlign !== 'left') continue;
    const source = isTableCellRun(run) ? 'table-cell' : 'freestanding';
    const mismatch: CenteringMismatch = {
      slide,
      text: snippet(run.t),
      boxW: Math.round(run.w * 10) / 10,
      inkW: Math.round(run.inkW * 10) / 10,
      emittedAlign,
      effectiveAlign: run.effectiveAlign,
      source,
    };
    (source === 'table-cell' ? tableCell : freestanding).push(mismatch);
  }
  return { freestanding, tableCell };
}

/**
 * Check B — text-over-diagram overlap. Flags GENUINE external occlusion: a native
 * text run that sits on top of a rasterized DIAGRAM/IMAGE by more than
 * TEXT_OVER_DIAGRAM_MIN_OVERLAP of its own area, AND whose source DOM element is
 * NOT inside that diagram's subtree. Each run is attributed to the single
 * most-overlapping raster layer it does not belong to.
 *
 * The ancestry guard removes a false positive: a diagram's OWN descendant text
 * (e.g. slide-7's `<svg class="radar">` axis labels — `<text class="radar-label">`
 * children of the SVG — that anchor outward but stay within the SVG's bounding
 * box) is part of the diagram, not text occluding it. Those runs land in the
 * overlapped raster's `descendantRunIdx` (computed from the live DOM via
 * `rasterRoot.contains(textEl)`), so they are skipped for that raster rather than
 * reported. Genuine external text — a caption/label authored OUTSIDE the diagram
 * that lands over it — is not a descendant and is still flagged.
 */
export function findDiagramOverlaps(
  slide: number,
  runs: TextRun[],
  rasterBoxes: RasterBox[],
): DiagramOverlap[] {
  const out: DiagramOverlap[] = [];
  for (const run of runs) {
    if (!isExportableRun(run)) continue;
    const textBox: Box = { x: run.x, y: run.y, w: run.w, h: run.h };
    let best: { layerId: number; frac: number } | null = null;
    for (const raster of rasterBoxes) {
      // Skip rasters this run is a DOM descendant of — it's part of that diagram,
      // not external occlusion. (A run can be inside one diagram yet still occlude
      // a different, unrelated diagram it is not a descendant of, so this is a
      // per-(run,raster) test, not a blanket per-run exclusion.)
      if (run.idx !== undefined && raster.descendantRunIdx?.has(run.idx)) continue;
      const frac = boxOverlapFraction(textBox, raster.box);
      if (frac > TEXT_OVER_DIAGRAM_MIN_OVERLAP && (!best || frac > best.frac)) {
        best = { layerId: raster.layerId, frac };
      }
    }
    if (best) {
      out.push({
        slide,
        text: snippet(run.t),
        overlapPct: Math.round(best.frac * 1000) / 10,
        layerId: best.layerId,
      });
    }
  }
  return out;
}

/** Aggregate both checks for one slide's measured runs + rasterized layer boxes. */
export function computeSlideTextFidelity(
  slide: number,
  measureResult: MeasureResult,
  rasterBoxes: RasterBox[],
): TextFidelityReport {
  const centering = findCenteringMismatches(slide, measureResult.runs);
  return {
    centeringMismatches: centering.freestanding,
    tableCellMismatches: centering.tableCell,
    diagramOverlaps: findDiagramOverlaps(slide, measureResult.runs, rasterBoxes),
  };
}

/**
 * Whether a rasterized layer represents a DIAGRAM or IMAGE — the only raster
 * kind Check B cares about. Text legitimately sits on top of card/section/panel
 * background rasters in the browser (intended design), so those are excluded;
 * only `<svg>`/`<img>`/`<canvas>` and diagram-named elements (radar, chart, …)
 * count. The motivating slide-7 case is `<svg class="radar">` whose enlarged
 * raster the native axis labels overlap.
 */
const DIAGRAM_TAGS = new Set(['svg', 'img', 'canvas', 'picture', 'video']);
const DIAGRAM_CLASS_RE = /\b(radar|chart|diagram|graph|viz|plot|sparkline|gauge|donut|sankey)\b/i;
export function isDiagramRaster(tagName: string | undefined, classes: string): boolean {
  if (tagName && DIAGRAM_TAGS.has(tagName.toLowerCase())) return true;
  return DIAGRAM_CLASS_RE.test(classes ?? '');
}

/**
 * Collect the bounds of every DIAGRAM/IMAGE layer the slide rasterized (drawn as
 * a picture rather than native shapes). Generic layers carry their own bounds and
 * tagName; component rasters (layerId ≥ 10000) only carry a selector, so their
 * box + element kind are read back from the still-live DOM relative to #stage.
 * Non-diagram rasters (card/section/background fills) are skipped — see Check B.
 *
 * Each diagram raster also records `descendantRunIdx`: the set of measured-text
 * `idx` values whose source element is a DOM descendant of that diagram's root.
 * These are the diagram's OWN labels (e.g. a radar `<svg>`'s `<text>` axis
 * labels), which legitimately sit inside the raster box and must not be flagged
 * as occlusion. Computed in the live DOM via `rasterRoot.contains(textEl)` — the
 * `data-html2pptx-measured` markers persist after `convertSlide` returns and are
 * only cleared when the next slide is measured, so this runs against this slide's
 * DOM. Without a usable selector a raster's `descendantRunIdx` is empty (it then
 * behaves exactly as before — geometry only).
 */
async function collectRasterBoxes(
  page: import('playwright').Page,
  layers: Layer[],
  decisions: LayerDecision[],
): Promise<RasterBox[]> {
  const byId = new Map(layers.map((l) => [l.id, l]));
  const out: RasterBox[] = [];
  // Selector that resolves each diagram raster's ROOT element, for the ancestry
  // test. Generic layers expose a unique `sourceSelector` (a stable
  // data-attribute selector) and fall back to the debug `path`; component rasters
  // only have `d.path` (their root selector).
  const rasterSelectors: Array<{ layerId: number; selector: string }> = [];
  const componentSelectors: Array<{ layerId: number; selector: string }> = [];
  for (const d of decisions) {
    if (d.outcome !== 'raster') continue;
    const layer = byId.get(d.layerId);
    if (layer) {
      if (!isDiagramRaster(layer.tagName, layer.path)) continue;
      out.push({
        layerId: d.layerId,
        box: { x: layer.bounds.x, y: layer.bounds.y, w: layer.bounds.width, h: layer.bounds.height },
      });
      const selector = layer.sourceSelector ?? layer.path;
      if (selector) rasterSelectors.push({ layerId: d.layerId, selector });
    } else if (d.path) {
      componentSelectors.push({ layerId: d.layerId, selector: d.path });
    }
  }

  if (componentSelectors.length > 0) {
    const resolved = await page.evaluate((entries) => {
      const stage = document.getElementById('stage');
      if (!stage) {
        return [] as Array<{ layerId: number; x: number; y: number; w: number; h: number; tagName: string; classes: string }>;
      }
      const sr = stage.getBoundingClientRect();
      const result: Array<{ layerId: number; x: number; y: number; w: number; h: number; tagName: string; classes: string }> = [];
      for (const { layerId, selector } of entries) {
        const el = document.querySelector(selector);
        if (!el) continue;
        const r = el.getBoundingClientRect();
        result.push({
          layerId,
          x: r.left - sr.left,
          y: r.top - sr.top,
          w: r.width,
          h: r.height,
          tagName: el.tagName,
          classes: Array.from(el.classList).join(' '),
        });
      }
      return result;
    }, componentSelectors);
    for (const r of resolved) {
      if (!isDiagramRaster(r.tagName, r.classes)) continue;
      out.push({ layerId: r.layerId, box: { x: r.x, y: r.y, w: r.w, h: r.h } });
      // Component rasters resolve to a diagram element via the same selector.
      rasterSelectors.push({ layerId: r.layerId, selector: componentSelectors.find((c) => c.layerId === r.layerId)!.selector });
    }
  }

  // Ancestry pass: for each diagram raster, find which measured text runs are DOM
  // descendants of its root. `node.contains()` is true for descendants AND the
  // node itself; an SVG `<text>` axis label is a descendant of its `<svg>`, so it
  // is correctly attributed to (and excluded from occluding) that raster.
  if (rasterSelectors.length > 0) {
    const descendants = await page.evaluate((entries) => {
      const result: Array<{ layerId: number; runIdx: number[] }> = [];
      const measured = Array.from(
        document.querySelectorAll('[data-html2pptx-measured]'),
      ).map((el) => ({
        el,
        idx: Number(el.getAttribute('data-html2pptx-measured')),
      }));
      for (const { layerId, selector } of entries) {
        const root = document.querySelector(selector);
        if (!root) continue;
        const runIdx: number[] = [];
        for (const m of measured) {
          if (Number.isFinite(m.idx) && root.contains(m.el)) runIdx.push(m.idx);
        }
        result.push({ layerId, runIdx });
      }
      return result;
    }, rasterSelectors);
    const descByLayer = new Map(descendants.map((d) => [d.layerId, new Set(d.runIdx)]));
    for (const raster of out) {
      const set = descByLayer.get(raster.layerId);
      if (set && set.size > 0) raster.descendantRunIdx = set;
    }
  }

  return out;
}

export interface ConvertPipelineOptions extends ConvertOptions {
  onProgress?: (message: string) => void;
  /** Cap per-layer LibreOffice diff work (ms); lower values speed integration tests. */
  perLayerDiffTimeoutMs?: number;
  /** Playwright browser channel (e.g. `'chromium'` for full Chrome headless). */
  browserChannel?: BrowserSessionOptions['channel'];
  /** Proactive browser recycle interval in slides (0 disables). */
  contextRecycleInterval?: number;
}

export async function withSlideRetry(
  attemptFn: () => Promise<void>,
  options: {
    recycleBrowser?: () => Promise<void>;
    onRetry?: (info: { attempt: number; delayMs: number; error: unknown }) => void;
  } = {},
): Promise<void> {
  let lastError: unknown;
  const retrySubscription = slideRetryPolicy.onRetry(({ attempt, delay, ...reason }) => {
    const error = 'error' in reason ? reason.error : reason.value;
    options.onRetry?.({ attempt, delayMs: delay, error });
  });

  try {
    await slideRetryPolicy.execute(attemptFn);
    return;
  } catch (err) {
    if (isPermanentResilienceError(err)) {
      throw err;
    }
    lastError = err;
  } finally {
    retrySubscription.dispose();
  }

  if (options.recycleBrowser) {
    await options.recycleBrowser();
    try {
      await attemptFn();
      return;
    } catch (err) {
      if (isPermanentResilienceError(err)) {
        throw err;
      }
      lastError = err;
    }
  }

  throw lastError instanceof Error ? lastError : new Error(String(lastError));
}

async function resolveOutputPath(inputPath: string, output?: string): Promise<string> {
  if (output) return path.resolve(output);
  const base = path.basename(inputPath, path.extname(inputPath));
  return path.join(path.dirname(path.resolve(inputPath)), `${base}.pptx`);
}

async function getSlidePartForIndex(
  pkg: PmlPackage,
  presentation: PmlPart,
  relAlloc: RelationshipAllocator,
  slideIndex: number,
): Promise<PmlPart> {
  if (slideIndex === 1) {
    return getFirstSlide(presentation);
  }
  return addSlide(pkg, presentation, relAlloc);
}

/** Full deck conversion pipeline (F1). */
export async function runConvertPipeline(
  input: string,
  options: ConvertPipelineOptions = {},
): Promise<number> {
  const log = getLogger().child({ component: 'convert' });
  const progress = options.onProgress ?? (() => {});

  let contract;
  try {
    contract = await validateDeckContract(input, { allowNetwork: options.allowNetwork });
  } catch (err) {
    if (err instanceof DeckContractError) {
      logError(
        log,
        classifyError(err),
        { err: err.message },
        'deck contract validation failed',
      );
      return EXIT_CODES.CONTRACT;
    }
    throw err;
  }

  // Track the temp sanitized HTML copy so it's always cleaned up on exit
  // (success or failure), unless --keep is set. Never touch the user's original.
  const sanitizedHtmlPath = contract.sanitizedHtmlPath;
  try {
  const outputPath = await resolveOutputPath(contract.htmlPath, options.output);
  try {
    await fs.mkdir(path.dirname(outputPath), { recursive: true });
    await fs.access(path.dirname(outputPath), fsSync.constants.W_OK);
  } catch {
    logError(log, ERROR_TYPE.IO_OUTPUT, { outputPath }, 'output path is not writable');
    return EXIT_CODES.CONVERSION;
  }

  const workDir = options.keep ?? (await fs.mkdtemp(path.join(os.tmpdir(), 'html2pptx-convert-')));
  if (options.keep) {
    await fs.mkdir(workDir, { recursive: true });
  }

  const pkg = await openTemplate();
  const presentation = await pkg.presentationPart();
  if (!presentation) {
    logError(log, ERROR_TYPE.CONVERSION, {}, 'template missing presentation part');
    return EXIT_CODES.CONVERSION;
  }

  const relAlloc = await RelationshipAllocator.fromPackage(pkg);
  const session = new BrowserSession({
    allowNetwork: options.allowNetwork,
    channel: options.browserChannel,
  });
  const deckHtmlPath = contract.sanitizedHtmlPath ?? contract.htmlPath;
  const deckUrl = session.resolveDeckUrl(deckHtmlPath, contract.inputDir);
  const contextRecycleInterval = options.contextRecycleInterval ?? DEFAULT_CONTEXT_RECYCLE_INTERVAL;

  // Allocate each slide's part exactly once per slideNumber so a retried
  // attempt reuses the same part instead of re-running addSlide (which would
  // append a duplicate/orphan slide to p:sldIdLst and corrupt the deck).
  const slidePartCache = new Map<number, PmlPart>();
  // Accumulate per-slide layer decisions so `--keep` can persist a structured
  // layer-decision log (D4 native-first ratio source for the scorer). A retried
  // attempt overwrites its slot, so the last successful attempt wins.
  const slideDecisions = new Map<number, LayerDecision[]>();
  // Per-slide text-fidelity findings (Check A centering, Check B text-over-
  // diagram). Only collected under --keep; a retried attempt overwrites its slot.
  const slideFidelity = new Map<number, TextFidelityReport>();
  const getOrAllocateSlidePart = async (slideNumber: number): Promise<PmlPart> => {
    const cached = slidePartCache.get(slideNumber);
    if (cached) return cached;
    const part = await getSlidePartForIndex(pkg, presentation, relAlloc, slideNumber);
    slidePartCache.set(slideNumber, part);
    return part;
  };

  const convertOneSlide = async (slideNumber: number): Promise<void> => {
    const slideLog = log.child({ slide: slideNumber, slideCount: contract.slideCount });
    const started = Date.now();
    await navigateToSlide(session.page, deckUrl, slideNumber);
    await prepareExportEnvironment(session.page);
    await injectKnownContent(session.page);

    const slidePart = await getOrAllocateSlidePart(slideNumber);
    // Reset to a blank scaffold at the start of every attempt so a retry after a
    // partial failure starts clean (no double-appended shapes/pictures); the
    // freshly-created builder re-seeds its shape-id allocator from the empty tree.
    await resetSpTree(slidePart);
    const builder = await SpTreeBuilder.create(pkg, slidePart, relAlloc);

    const slideResult = await convertSlide(session.page, slidePart, builder, {
      workDir: path.join(workDir, `slide-${slideNumber}`),
      timeoutMs: options.perLayerDiffTimeoutMs,
      onLayerDecision: (d) => {
        slideLog.debug(
          {
            layer: d.layerId,
            outcome: d.outcome,
            reason: d.reason,
            diffPixelRatio: d.diffPixelRatio,
          },
          'layer decision',
        );
        if (options.keep) {
          progress(`  layer ${d.layerId}: ${d.outcome}${d.reason ? ` (${d.reason})` : ''}`);
        }
      },
    });

    slideDecisions.set(slideNumber, slideResult.decisions);

    if (options.keep) {
      // Compute deterministic text-fidelity checks while the page is still on this
      // slide (component raster bounds are read back from the live DOM). Failures
      // here must never break a conversion — this is reporting only.
      try {
        const rasterBoxes = await collectRasterBoxes(
          session.page,
          slideResult.layers,
          slideResult.decisions,
        );
        slideFidelity.set(
          slideNumber,
          computeSlideTextFidelity(slideNumber, slideResult.measureResult, rasterBoxes),
        );
      } catch (err) {
        slideLog.debug(
          { err: err instanceof Error ? err.message : String(err) },
          'text-fidelity computation skipped',
        );
      }
    }

    await builder.finalize();
    slideLog.info({ durationMs: Date.now() - started }, 'slide converted');
  };

  try {
    await session.launch();
    await session.setupFileSandbox(contract.inputDir);

    for (let slideNumber = 1; slideNumber <= contract.slideCount; slideNumber += 1) {
      progress(`Slide ${slideNumber}/${contract.slideCount}`);
      const slideWorkDir = path.join(workDir, `slide-${slideNumber}`);
      await session.startTracing();
      try {
        await withSlideRetry(() => convertOneSlide(slideNumber), {
          onRetry: ({ attempt, delayMs, error }) => {
            log.warn(
              {
                slide: slideNumber,
                attempt,
                delayMs,
                err: error instanceof Error ? error.message : String(error),
              },
              'transient failure, retrying slide conversion',
            );
            progress(`  slide ${slideNumber}: transient failure, retry ${attempt} in ${delayMs}ms`);
          },
          recycleBrowser: async () => {
            log.warn({ slide: slideNumber }, 'recycling browser session');
            progress(`  slide ${slideNumber}: recycling browser session`);
            await session.recycle();
            await session.setupFileSandbox(contract.inputDir);
          },
        });
        await session.stopTracing();
      } catch (err) {
        let tracePath: string | undefined;
        if (options.keep) {
          await fs.mkdir(slideWorkDir, { recursive: true });
          tracePath = path.join(slideWorkDir, 'trace.zip');
          try {
            await session.stopTracing({ path: tracePath });
          } catch (traceErr) {
            log.warn(
              {
                slide: slideNumber,
                err: traceErr instanceof Error ? traceErr.message : String(traceErr),
              },
              'failed to capture Playwright trace',
            );
            tracePath = undefined;
          }
        } else {
          await session.stopTracing();
        }

        logError(
          log,
          classifyError(err),
          {
            slide: slideNumber,
            err: err instanceof Error ? err.message : String(err),
            ...(tracePath ? { tracePath } : {}),
          },
          'slide conversion failed',
        );
        throw err;
      }

      if (
        contextRecycleInterval > 0
        && slideNumber % contextRecycleInterval === 0
        && slideNumber < contract.slideCount
      ) {
        log.info({ slide: slideNumber, interval: contextRecycleInterval }, 'proactive browser recycle');
        progress(`  proactive browser recycle after slide ${slideNumber}`);
        await session.recycle();
        await session.setupFileSandbox(contract.inputDir);
      }
    }
  } finally {
    await session.close();
  }

  try {
    await writePackage(pkg, outputPath);
  } catch (err) {
    logError(
      log,
      ERROR_TYPE.IO_OUTPUT,
      { err: (err as Error).message, outputPath },
      'failed to write PPTX',
    );
    return EXIT_CODES.CONVERSION;
  }

  const validation = await validatePptxOutput(outputPath);
  if (!validation.ok) {
    logError(
      log,
      classifyPptxValidationError(validation.message ?? ''),
      { err: validation.message, outputPath },
      'output PPTX failed validation',
    );
    if (!options.keep) {
      await fs.rm(outputPath, { force: true }).catch(() => undefined);
    }
    return EXIT_CODES.CONVERSION;
  }

  log.info({ outputPath }, 'wrote PPTX');

  if (options.keep) {
    // Structured layer-decision log: native vs raster per layer, per slide.
    // Feeds the deck scorer's D4 (native-first ratio) without changing output.
    const decisionsOut = [...slideDecisions.entries()]
      .sort((a, b) => a[0] - b[0])
      .map(([slide, decisions]) => ({ slide, decisions }));
    await fs
      .writeFile(
        path.join(workDir, 'layer-decisions.json'),
        JSON.stringify(decisionsOut, null, 2),
      )
      .catch((err) => {
        log.debug({ err: (err as Error).message }, 'failed to write layer-decisions.json');
      });

    // Deterministic text-fidelity report: centering mismatches (Check A) and
    // text-over-diagram overlaps (Check B). Informational — fed to the scorer.
    const fidelityOut: TextFidelityReport = {
      centeringMismatches: [],
      tableCellMismatches: [],
      diagramOverlaps: [],
    };
    for (const [, report] of [...slideFidelity.entries()].sort((a, b) => a[0] - b[0])) {
      fidelityOut.centeringMismatches.push(...report.centeringMismatches);
      fidelityOut.tableCellMismatches.push(...report.tableCellMismatches);
      fidelityOut.diagramOverlaps.push(...report.diagramOverlaps);
    }
    await fs
      .writeFile(
        path.join(workDir, 'text-fidelity.json'),
        JSON.stringify(fidelityOut, null, 2),
      )
      .catch((err) => {
        log.debug({ err: (err as Error).message }, 'failed to write text-fidelity.json');
      });
  }

  if (!options.keep) {
    await fs.rm(workDir, { recursive: true, force: true }).catch((err) => {
      log.debug({ workDir, err: (err as Error).message }, 'cleanup failed');
    });
  }

  if (options.check) {
    const maxDiffPixelRatio = Number.parseFloat(options.threshold ?? '0.01');
    if (Number.isNaN(maxDiffPixelRatio) || maxDiffPixelRatio < 0) {
      logError(
        log,
        ERROR_TYPE.CONTRACT_DECK,
        {},
        'invalid --threshold value (expected non-negative number)',
      );
      return EXIT_CODES.CONTRACT;
    }

    if (!(await isRendererAvailable())) {
      logError(log, ERROR_TYPE.SUBPROCESS_LIBREOFFICE, {}, 'PPTX renderer unavailable for --check');
      log.error({}, 'Install LibreOffice (soffice) and Ghostscript (gs)');
      log.error({}, 'macOS: brew install --cask libreoffice && brew install ghostscript');
      log.error({}, 'Linux: apt install libreoffice ghostscript');
      return EXIT_CODES.BROWSER;
    }

    try {
      const report = await runFullSlideDiff(
        { htmlPath: deckHtmlPath, pptxPath: outputPath },
        { maxDiffPixelRatio, keepDir: options.keep, allowNetwork: options.allowNetwork },
      );
      log.info({ pass: report.pass, slideCount: report.slides.length }, formatReportSummary(report));
      if (options.keep) {
        await writeDiffReport(report, options.keep);
      }
      if (!report.pass) {
        logError(log, ERROR_TYPE.DIFF_THRESHOLD, { pass: report.pass }, 'visual diff threshold exceeded');
        return EXIT_CODES.DIFF;
      }
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      const errorType = classifyError(err);
      if (/LibreOffice|soffice|Ghostscript|\bgs\b/i.test(message)) {
        logError(log, errorType, { err: message }, '--check failed');
        return EXIT_CODES.BROWSER;
      }
      logError(log, errorType, { err: message }, '--check failed');
      return EXIT_CODES.DIFF;
    }
  }

  return EXIT_CODES.SUCCESS;
  } finally {
    // Remove the temp sanitized HTML copy on every exit path (return or throw)
    // unless --keep preserves artifacts. The user's original is never deleted.
    if (sanitizedHtmlPath && !options.keep) {
      await fs.rm(sanitizedHtmlPath, { force: true }).catch(() => undefined);
    }
  }
}
