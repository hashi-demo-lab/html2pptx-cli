import fs from 'node:fs/promises';
import path from 'node:path';
import type { Page } from 'playwright';
import type { XElement } from 'openxmlsdkts';
import pixelmatch from 'pixelmatch';
import { PNG } from 'pngjs';
import sharp from 'sharp';
import {
  buildLayerDiffCacheKey,
  getCachedLayerDiffRender,
  isLayerDiffCacheEnabled,
  putCachedLayerDiffRender,
  resolveLayerDiffCacheDir,
} from '../cache/layer-diff-cache.js';
import { shouldSkipLayerDiff } from './deterministic-mappers.js';
import { getLogger } from '../logging/logger.js';
import { cropPng } from '../png/process.js';
import { writeThrowawaySlide } from '../pptx/throwaway-slide.js';
import { renderPptxToPngs, isRendererAvailable } from '../render/pptx-to-png.js';
import { libreOfficeRenderPolicy } from '../resilience/policies.js';
import { runWithAbortTimeout } from '../subprocess/managed.js';
import { captureLayerReference } from '../compositor/raster.js';
import type { StageCapture } from '../browser/capture.js';
import type { Layer, LayerBounds } from '../compositor/layer.js';

/** KTD13 default per-layer diff profile. */
export const DEFAULT_PER_LAYER_THRESHOLD = 0.1;
export const DEFAULT_PER_LAYER_MAX_DIFF_RATIO = 0.12;
/** @deprecated Renamed to {@link DEFAULT_PER_LAYER_MAX_DIFF_RATIO}. */
export const DEFAULT_MAX_DIFF_PIXEL_RATIO = DEFAULT_PER_LAYER_MAX_DIFF_RATIO;
export const DEFAULT_PER_LAYER_TIMEOUT_MS = 60_000;

export interface PerLayerDiffOptions {
  /** pixelmatch per-pixel color tolerance (KTD10) */
  threshold?: number;
  /** Fraction of differing pixels allowed (KTD13) */
  maxDiffPixelRatio?: number;
  timeoutMs?: number;
  /** Reuse one full-stage screenshot per slide during browser reference capture. */
  stageCapture?: StageCapture;
  /** Override cacache root; `false` disables caching for this call. */
  cacheDir?: string | false;
  /** Explicitly enable/disable layer diff render cache. */
  cache?: boolean;
  /** Cancels LibreOffice/Ghostscript renders when a layer deadline elapses. */
  abortSignal?: AbortSignal;
}

export interface PerLayerDiffResult {
  pass: boolean;
  diffPixels: number;
  totalPixels: number;
  diffPixelRatio: number;
  timedOut?: boolean;
}

/**
 * Bring the browser reference and native candidate crops to the same pixel
 * dimensions before comparison. The reference is cropped out of the stage
 * screenshot at the context's deviceScaleFactor (real device pixels), while the
 * native candidate is rendered by LibreOffice at 1x stage resolution, so the
 * same CSS-px bounds yield different pixel sizes. Without this every native
 * candidate hits the dimension-mismatch branch (diffPixelRatio 1) and falls
 * back to raster. Downscale whichever crop is larger to the smaller's size.
 */
export async function normalizeCropSizes(
  reference: Buffer,
  candidate: Buffer,
): Promise<{ reference: Buffer; candidate: Buffer }> {
  const [refMeta, candMeta] = await Promise.all([
    sharp(reference).metadata(),
    sharp(candidate).metadata(),
  ]);
  const refW = refMeta.width ?? 0;
  const refH = refMeta.height ?? 0;
  const candW = candMeta.width ?? 0;
  const candH = candMeta.height ?? 0;
  if (refW === candW && refH === candH) return { reference, candidate };

  const width = Math.min(refW, candW);
  const height = Math.min(refH, candH);
  if (width <= 0 || height <= 0) return { reference, candidate };

  const resize = (buf: Buffer) => sharp(buf).resize(width, height, { fit: 'fill' }).png().toBuffer();
  return {
    reference: refW === width && refH === height ? reference : await resize(reference),
    candidate: candW === width && candH === height ? candidate : await resize(candidate),
  };
}

export function compareLayerImages(
  reference: Buffer,
  candidate: Buffer,
  options: PerLayerDiffOptions = {},
): PerLayerDiffResult {
  const threshold = options.threshold ?? DEFAULT_PER_LAYER_THRESHOLD;
  const maxDiffPixelRatio = options.maxDiffPixelRatio ?? DEFAULT_PER_LAYER_MAX_DIFF_RATIO;

  const ref = PNG.sync.read(reference);
  const cand = PNG.sync.read(candidate);

  if (ref.width !== cand.width || ref.height !== cand.height) {
    const totalPixels = Math.max(ref.width * ref.height, cand.width * cand.height);
    return { pass: false, diffPixels: totalPixels, totalPixels, diffPixelRatio: 1 };
  }

  const width = ref.width;
  const height = ref.height;
  if (width === 0 || height === 0) {
    return { pass: false, diffPixels: 0, totalPixels: 0, diffPixelRatio: 1 };
  }

  const refData = cropRgba(ref, width, height);
  const candData = cropRgba(cand, width, height);
  const diff = new PNG({ width, height });

  const diffPixels = pixelmatch(refData, candData, diff.data, width, height, {
    threshold,
    includeAA: true,
  });

  const totalPixels = width * height;
  const diffPixelRatio = diffPixels / totalPixels;

  return {
    pass: diffPixelRatio <= maxDiffPixelRatio,
    diffPixels,
    totalPixels,
    diffPixelRatio,
  };
}

function cropRgba(src: PNG, width: number, height: number): Buffer {
  const out = Buffer.alloc(width * height * 4);
  for (let y = 0; y < height; y += 1) {
    const srcRow = y * src.width * 4;
    const dstRow = y * width * 4;
    src.data.copy(out, dstRow, srcRow, srcRow + width * 4);
  }
  return out;
}

export async function cropPngToBounds(pngBuffer: Buffer, bounds: LayerBounds): Promise<Buffer> {
  const meta = await sharp(pngBuffer).metadata();
  const srcWidth = meta.width ?? 0;
  const srcHeight = meta.height ?? 0;
  const x = Math.max(0, Math.round(bounds.x));
  const y = Math.max(0, Math.round(bounds.y));
  const width = Math.min(Math.round(bounds.width), srcWidth - x);
  const height = Math.min(Math.round(bounds.height), srcHeight - y);

  if (width <= 0 || height <= 0) {
    throw new Error(`Invalid crop bounds ${JSON.stringify(bounds)} for ${srcWidth}×${srcHeight} PNG`);
  }

  return cropPng(pngBuffer, x, y, width, height);
}

export async function withTimeout<T>(
  promise: Promise<T>,
  timeoutMs: number,
): Promise<{ value?: T; timedOut: boolean }> {
  if (timeoutMs <= 0) {
    return { timedOut: true };
  }

  let timer: ReturnType<typeof setTimeout> | undefined;
  try {
    return await Promise.race([
      promise.then((value) => ({ value, timedOut: false as const })),
      new Promise<{ timedOut: true }>((resolve) => {
        timer = setTimeout(() => resolve({ timedOut: true }), timeoutMs);
      }),
    ]);
  } finally {
    if (timer) clearTimeout(timer);
  }
}

function timedOutLayerResult(): PerLayerDiffResult {
  return { pass: false, diffPixels: 0, totalPixels: 0, diffPixelRatio: 1, timedOut: true };
}

export function createDeterministicDiffPassResult(): PerLayerDiffResult {
  return { pass: true, diffPixels: 0, totalPixels: 0, diffPixelRatio: 0 };
}

async function renderNativeCrop(
  fragment: XElement | XElement[],
  layer: Layer,
  workDir: string,
  options: PerLayerDiffOptions,
): Promise<Buffer> {
  const cacheEnabled = options.cache ?? (options.cacheDir !== false && isLayerDiffCacheEnabled());
  const cacheDir = options.cacheDir === false ? undefined : (options.cacheDir ?? resolveLayerDiffCacheDir());
  const cacheKey = buildLayerDiffCacheKey(fragment, layer.bounds);

  if (cacheEnabled && cacheDir) {
    const cached = await getCachedLayerDiffRender(cacheDir, cacheKey);
    if (cached) {
      return cached;
    }
  }

  await fs.mkdir(workDir, { recursive: true });
  const pptxPath = path.join(workDir, `layer-${layer.id}.pptx`);

  await writeThrowawaySlide(fragment, pptxPath);
  const pngPaths = await libreOfficeRenderPolicy.execute(() =>
    renderPptxToPngs(pptxPath, workDir, { signal: options.abortSignal }),
  );
  const nativeFull = await fs.readFile(pngPaths[0]);
  const nativeCrop = await cropPngToBounds(nativeFull, layer.bounds);

  if (cacheEnabled && cacheDir) {
    try {
      await putCachedLayerDiffRender(cacheDir, cacheKey, nativeCrop);
    } catch (err) {
      getLogger().child({ component: 'per-layer-diff', layer: layer.id }).warn(
        { err: (err as Error).message },
        'layer diff cache write failed',
      );
    }
  }

  return nativeCrop;
}

/**
 * Render a native fragment via throwaway slide + pptx-to-png and compare to browser crop (KTD5).
 */
export async function diffNativeFragment(
  page: Page,
  layer: Layer,
  fragment: XElement | XElement[],
  workDir: string,
  options: PerLayerDiffOptions = {},
): Promise<PerLayerDiffResult> {
  if (shouldSkipLayerDiff(layer)) {
    return createDeterministicDiffPassResult();
  }

  const totalTimeoutMs = options.timeoutMs ?? DEFAULT_PER_LAYER_TIMEOUT_MS;
  const deadline = Date.now() + totalTimeoutMs;
  const remainingMs = () => Math.max(0, deadline - Date.now());

  if (!(await isRendererAvailable())) {
    return { pass: false, diffPixels: 0, totalPixels: 0, diffPixelRatio: 1 };
  }

  try {
    const renderOutcome = await runWithAbortTimeout(
      (signal) => renderNativeCrop(fragment, layer, workDir, { ...options, abortSignal: signal }),
      remainingMs(),
    );
    if (renderOutcome.timedOut) return timedOutLayerResult();
    const nativeCrop = renderOutcome.value!;

    const captureOutcome = await withTimeout(
      captureLayerReference(page, layer, undefined, { stageCapture: options.stageCapture }),
      remainingMs(),
    );
    if (captureOutcome.timedOut) return timedOutLayerResult();
    const browserCrop = captureOutcome.value!;

    const compareOutcome = await withTimeout(
      normalizeCropSizes(browserCrop, nativeCrop).then(
        ({ reference, candidate }) => compareLayerImages(reference, candidate, options),
      ),
      remainingMs(),
    );
    if (compareOutcome.timedOut) return timedOutLayerResult();
    return compareOutcome.value!;
  } catch (err) {
    getLogger().child({ component: 'per-layer-diff', layer: layer.id, path: layer.path }).warn(
      { err: (err as Error).message },
      'per-layer diff render failed',
    );
    return { pass: false, diffPixels: 0, totalPixels: 0, diffPixelRatio: 1 };
  }
}
