import fs from 'node:fs/promises';
import path from 'node:path';
import type { Page } from 'playwright';
import type { XElement } from 'openxmlsdkts';
import pixelmatch from 'pixelmatch';
import { PNG } from 'pngjs';
import { writeThrowawaySlide } from '../pptx/throwaway-slide.js';
import { renderPptxToPngs, isRendererAvailable } from '../render/pptx-to-png.js';
import { captureLayerReference } from '../compositor/raster.js';
import type { Layer, LayerBounds } from '../compositor/layer.js';

/** KTD13 default per-layer diff profile. */
export const DEFAULT_PER_LAYER_THRESHOLD = 0.1;
export const DEFAULT_MAX_DIFF_PIXEL_RATIO = 0.12;
export const DEFAULT_PER_LAYER_TIMEOUT_MS = 60_000;

export interface PerLayerDiffOptions {
  /** pixelmatch per-pixel color tolerance (KTD10) */
  threshold?: number;
  /** Fraction of differing pixels allowed (KTD13) */
  maxDiffPixelRatio?: number;
  timeoutMs?: number;
}

export interface PerLayerDiffResult {
  pass: boolean;
  diffPixels: number;
  totalPixels: number;
  diffPixelRatio: number;
  timedOut?: boolean;
}

export function compareLayerImages(
  reference: Buffer,
  candidate: Buffer,
  options: PerLayerDiffOptions = {},
): PerLayerDiffResult {
  const threshold = options.threshold ?? DEFAULT_PER_LAYER_THRESHOLD;
  const maxDiffPixelRatio = options.maxDiffPixelRatio ?? DEFAULT_MAX_DIFF_PIXEL_RATIO;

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

export function cropPngToBounds(pngBuffer: Buffer, bounds: LayerBounds): Buffer {
  const src = PNG.sync.read(pngBuffer);
  const x = Math.max(0, Math.round(bounds.x));
  const y = Math.max(0, Math.round(bounds.y));
  const width = Math.min(Math.round(bounds.width), src.width - x);
  const height = Math.min(Math.round(bounds.height), src.height - y);

  if (width <= 0 || height <= 0) {
    throw new Error(`Invalid crop bounds ${JSON.stringify(bounds)} for ${src.width}×${src.height} PNG`);
  }

  const cropped = new PNG({ width, height });
  for (let row = 0; row < height; row += 1) {
    const srcStart = ((y + row) * src.width + x) * 4;
    const dstStart = row * width * 4;
    src.data.copy(cropped.data, dstStart, srcStart, srcStart + width * 4);
  }

  return PNG.sync.write(cropped);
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
  const totalTimeoutMs = options.timeoutMs ?? DEFAULT_PER_LAYER_TIMEOUT_MS;
  const deadline = Date.now() + totalTimeoutMs;
  const remainingMs = () => Math.max(0, deadline - Date.now());

  if (!(await isRendererAvailable())) {
    return { pass: false, diffPixels: 0, totalPixels: 0, diffPixelRatio: 1 };
  }

  try {
    await fs.mkdir(workDir, { recursive: true });
    const pptxPath = path.join(workDir, `layer-${layer.id}.pptx`);

    const writeOutcome = await withTimeout(writeThrowawaySlide(fragment, pptxPath), remainingMs());
    if (writeOutcome.timedOut) return timedOutLayerResult();

    const renderOutcome = await withTimeout(renderPptxToPngs(pptxPath, workDir), remainingMs());
    if (renderOutcome.timedOut) return timedOutLayerResult();
    const pngPaths = renderOutcome.value!;

    const nativeFull = await fs.readFile(pngPaths[0]);
    const nativeCrop = cropPngToBounds(nativeFull, layer.bounds);

    const captureOutcome = await withTimeout(captureLayerReference(page, layer), remainingMs());
    if (captureOutcome.timedOut) return timedOutLayerResult();
    const browserCrop = captureOutcome.value!;

    const compareOutcome = await withTimeout(
      Promise.resolve(compareLayerImages(browserCrop, nativeCrop, options)),
      remainingMs(),
    );
    if (compareOutcome.timedOut) return timedOutLayerResult();
    return compareOutcome.value!;
  } catch (err) {
    console.warn(
      `Per-layer diff render failed for layer ${layer.id} (${layer.path}): ${(err as Error).message}`,
    );
    return { pass: false, diffPixels: 0, totalPixels: 0, diffPixelRatio: 1 };
  }
}
