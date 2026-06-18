import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import type { Page } from 'playwright';
import type { PmlPart } from 'openxmlsdkts';
import type { XElement } from 'openxmlsdkts';
import { applyTextExclusion } from '../browser/text-exclusion.js';
import { decomposeLayers } from './decompose.js';
import type { Layer, LayerTypeHint } from './layer.js';
import { tryLinearGradientMapper } from './native-mappers/linear-gradient.js';
import { tryRoundedRectMapper } from './native-mappers/rounded-rect.js';
import { applyOuterShadow } from './native-mappers/shadow.js';
import { captureLayerRaster } from './raster.js';
import { boundsFromPx, type SpTreeBuilder } from '../pptx/sp-tree.js';
import { diffNativeFragment, type PerLayerDiffOptions } from '../diff/per-layer.js';
import { measureSlideText, type MeasureResult } from '../text/measure.js';
import { appendTextRuns } from '../text/textbox.js';

export interface LayerDecision {
  layerId: number;
  typeHint: LayerTypeHint;
  path: string;
  outcome: 'native' | 'raster' | 'skipped';
  reason?: string;
  diffPixelRatio?: number;
}

export interface ConvertSlideOptions extends PerLayerDiffOptions {
  workDir?: string;
  onLayerDecision?: (decision: LayerDecision) => void;
}

function tryBuildNativeFragment(layer: Layer, shapeId: number): XElement | null {
  let shape: XElement | null = null;

  if (layer.typeHint === 'linear-gradient') {
    shape = tryLinearGradientMapper(layer, shapeId);
  } else if (layer.typeHint === 'solid-rect') {
    shape = tryRoundedRectMapper(layer, shapeId);
  }

  if (!shape) return null;

  if (layer.styles.boxShadow && layer.styles.boxShadow !== 'none') {
    applyOuterShadow(shape, layer.styles.boxShadow);
  }

  return shape;
}

/**
 * Decompose visual layers on the current slide, diff-gate native mappers, raster fallback, then text.
 */
export async function convertSlide(
  page: Page,
  _slidePart: PmlPart,
  builder: SpTreeBuilder,
  options: ConvertSlideOptions = {},
): Promise<{ layers: Layer[]; measureResult: MeasureResult; decisions: LayerDecision[] }> {
  const measureResult = await measureSlideText(page);
  await applyTextExclusion(page, measureResult);

  const layers = await decomposeLayers(page);
  const workDir = options.workDir ?? await fs.mkdtemp(path.join(os.tmpdir(), 'html2pptx-layer-'));
  const decisions: LayerDecision[] = [];

  for (const layer of layers) {
    if (layer.typeHint === 'complex') {
      const decision: LayerDecision = {
        layerId: layer.id,
        typeHint: layer.typeHint,
        path: layer.path,
        outcome: 'raster',
        reason: 'complex layer',
      };
      decisions.push(decision);
      options.onLayerDecision?.(decision);
      const png = await captureLayerRaster(page, layer, measureResult);
      await builder.appendPicture(png, boundsFromPx(layer.bounds.x, layer.bounds.y, layer.bounds.width, layer.bounds.height), `Raster ${layer.id}`);
      continue;
    }

    const shapeId = builder.getIdAllocator().allocate();
    const fragment = tryBuildNativeFragment(layer, shapeId);

    if (!fragment) {
      const decision: LayerDecision = {
        layerId: layer.id,
        typeHint: layer.typeHint,
        path: layer.path,
        outcome: 'raster',
        reason: 'no native mapper',
      };
      decisions.push(decision);
      options.onLayerDecision?.(decision);
      const png = await captureLayerRaster(page, layer, measureResult);
      await builder.appendPicture(png, boundsFromPx(layer.bounds.x, layer.bounds.y, layer.bounds.width, layer.bounds.height), `Raster ${layer.id}`);
      continue;
    }

    const diff = await diffNativeFragment(page, layer, fragment, path.join(workDir, `layer-${layer.id}`), options);

    if (diff.timedOut) {
      console.warn(`Per-layer diff timed out for layer ${layer.id} (${layer.path}); using raster fallback`);
    }

    if (diff.pass) {
      const decision: LayerDecision = {
        layerId: layer.id,
        typeHint: layer.typeHint,
        path: layer.path,
        outcome: 'native',
        diffPixelRatio: diff.diffPixelRatio,
      };
      decisions.push(decision);
      options.onLayerDecision?.(decision);
      builder.appendShape(fragment);
      continue;
    }

    const decision: LayerDecision = {
      layerId: layer.id,
      typeHint: layer.typeHint,
      path: layer.path,
      outcome: 'raster',
      reason: diff.timedOut ? 'diff timeout' : 'diff mismatch',
      diffPixelRatio: diff.diffPixelRatio,
    };
    decisions.push(decision);
    options.onLayerDecision?.(decision);
    const png = await captureLayerRaster(page, layer, measureResult);
    await builder.appendPicture(png, boundsFromPx(layer.bounds.x, layer.bounds.y, layer.bounds.width, layer.bounds.height), `Raster ${layer.id}`);
  }

  appendTextRuns(builder, measureResult);

  return { layers, measureResult, decisions };
}
