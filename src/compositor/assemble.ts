import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import type { Page } from 'playwright';
import type { PmlPart } from 'openxmlsdkts';
import type { XElement } from 'openxmlsdkts';
import { P } from 'openxmlsdkts';
import { applyTextExclusion } from '../browser/text-exclusion.js';
import { StageCapture } from '../browser/capture.js';
import {
  discoverComponents,
  discoverLegendSwatches,
  orderComponentsForPaint,
  selectorsForSpecs,
  type SwatchBox,
} from './component-discovery.js';
import { mapComponent, matchComponent, type ComponentSpec, type MapperResult } from './component-registry.js';
import { decomposeLayers } from './decompose.js';
import type { Layer, LayerTypeHint } from './layer.js';
import { tryLinearGradientMapper } from './native-mappers/linear-gradient.js';
import { tryAccentBarMapper, tryRoundedRectMapper } from './native-mappers/rounded-rect.js';
import { applyOuterShadow } from './native-mappers/shadow.js';
import { buildSliderShapes, collectSliders, type SliderGeom } from './native-mappers/slider.js';
import { captureLayerRaster, captureLayerRasterAdaptive, hideComponentTextForRaster, readOriginalImageBytes } from './raster.js';
import { boundsFromPx, type SpTreeBuilder } from '../pptx/sp-tree.js';
import { diffNativeFragment, type PerLayerDiffOptions } from '../diff/per-layer.js';
import { getLogger } from '../logging/logger.js';
import { clearMeasuredMarkers, measureSlideText, type MeasureResult, type TextRun } from '../text/measure.js';
import { appendTextRuns } from '../text/textbox.js';
import { isTableCellRun } from '../text/table-text.js';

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

function tryBuildNativeFragment(
  layer: Layer,
  shapeId: number,
  allocateId?: () => number,
): XElement[] | null {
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

  const shapes = [shape];
  if (allocateId && layer.styles.accentBorder) {
    // Single-side accent border (callout left bar) paints above the fill.
    const accent = tryAccentBarMapper(layer, allocateId());
    if (accent) shapes.push(accent);
  }
  return shapes;
}

function reserveMapperIds(builder: SpTreeBuilder, shapeIdStart: number, result: MapperResult): void {
  let maxUsed = shapeIdStart - 1;
  for (const shape of result.shapes) {
    for (const el of shape.descendants()) {
      if (el.name !== P.cNvPr) continue;
      const raw = el.attribute('id')?.value;
      if (raw) maxUsed = Math.max(maxUsed, parseInt(raw, 10));
    }
  }

  const targetNext = Math.max(result.nextShapeId, maxUsed + 1);
  const idsUsed = targetNext - shapeIdStart;
  for (let i = 1; i < idsUsed; i += 1) {
    builder.getIdAllocator().allocate();
  }
}

function runsWithinBounds(runs: TextRun[], bounds: ComponentSpec['bounds']): TextRun[] {
  return runs.filter(
    (run) =>
      run.x >= bounds.x - 1
      && run.y >= bounds.y - 1
      && run.x + run.w <= bounds.x + bounds.w + 1
      && run.y + run.h <= bounds.y + bounds.h + 1,
  );
}

function enrichComponentSpec(spec: ComponentSpec, measureResult: MeasureResult): ComponentSpec {
  const entry = matchComponent(spec);
  if (!entry || entry.tagName !== 'TABLE') return spec;
  const runs = runsWithinBounds(measureResult.runs, spec.bounds).filter(isTableCellRun);
  if (runs.length === 0) return spec;
  return { ...spec, meta: { ...spec.meta, runs } };
}

function specToLayer(spec: ComponentSpec, id: number): Layer {
  return {
    id,
    bounds: {
      x: spec.bounds.x,
      y: spec.bounds.y,
      width: spec.bounds.w,
      height: spec.bounds.h,
    },
    zIndex: 0,
    typeHint: 'solid-rect',
    styles: {
      backgroundColor: 'transparent',
      backgroundImage: 'none',
      borderTopLeftRadius: '0px',
      borderTopRightRadius: '0px',
      borderBottomLeftRadius: '0px',
      borderBottomRightRadius: '0px',
      boxShadow: 'none',
      opacity: 1,
    },
    tagName: spec.tagName.toLowerCase(),
    path: spec.rootSelector,
    sourceSelector: spec.sourceSelector ?? spec.rootSelector,
  };
}

/** Synthetic solid-rect layer for a recovered legend swatch box. */
function swatchToLayer(swatch: SwatchBox, id: number): Layer {
  const radius = `${swatch.radius}px`;
  return {
    id,
    bounds: {
      x: swatch.bounds.x,
      y: swatch.bounds.y,
      width: swatch.bounds.w,
      height: swatch.bounds.h,
    },
    zIndex: 0,
    typeHint: 'solid-rect',
    styles: {
      backgroundColor: swatch.color,
      backgroundImage: 'none',
      borderTopLeftRadius: radius,
      borderTopRightRadius: radius,
      borderBottomLeftRadius: radius,
      borderBottomRightRadius: radius,
      boxShadow: 'none',
      opacity: 1,
    },
    tagName: 'span',
    path: 'legend-swatch',
    sourceSelector: '',
  };
}

/**
 * Emit legend swatch colour boxes as native solid rects. These boxes are dropped
 * by the generic decompose pass because their `.radar-legend` ancestor is measured
 * as one text block and hidden (visibility:hidden) before raster capture; the
 * swatches inherit that hidden visibility, so they never reach the output. Painting
 * them as native rects here keeps the green/blue squares visible regardless.
 */
function emitLegendSwatches(builder: SpTreeBuilder, swatches: SwatchBox[]): void {
  for (const swatch of swatches) {
    const shapeId = builder.getIdAllocator().allocate();
    const shapes = tryBuildNativeFragment(swatchToLayer(swatch, shapeId), shapeId);
    for (const shape of shapes ?? []) builder.appendShape(shape);
  }
}

/**
 * Emit native rail + thumb shapes for `input[type=range]` controls. The `.calc`
 * mapper paints the calculator chrome natively but never the slider sub-controls,
 * so the rails and thumbs were dropped. These reconstruct them from the measured
 * DOM geometry and paint above the component band (below the text band).
 */
function emitSliders(builder: SpTreeBuilder, sliders: SliderGeom[]): void {
  if (sliders.length === 0) return;
  const shapes = buildSliderShapes(sliders, () => builder.getIdAllocator().allocate());
  for (const shape of shapes) {
    builder.appendShape(shape);
  }
}

async function processComponent(
  page: Page,
  spec: ComponentSpec,
  builder: SpTreeBuilder,
  measureResult: MeasureResult,
  workDir: string,
  options: ConvertSlideOptions,
  decisions: LayerDecision[],
  layerId: number,
): Promise<void> {
  const entry = matchComponent(spec);
  if (!entry) return;

  const shapeIdStart = builder.getIdAllocator().allocate();
  const result = mapComponent(enrichComponentSpec(spec, measureResult), shapeIdStart);
  reserveMapperIds(builder, shapeIdStart, result);

  const syntheticLayer = specToLayer(spec, layerId);
  let useNative = result.shapes.length > 0 && !result.preferRasterFallback;
  let diffPixelRatio: number | undefined;

  if (useNative) {
    const diff = await diffNativeFragment(
      page,
      syntheticLayer,
      result.shapes,
      path.join(workDir, `component-${layerId}`),
      options,
    );
    if (diff.timedOut) {
      getLogger().child({ component: 'assemble', layer: layerId, selector: spec.rootSelector }).warn(
        {},
        'per-layer diff timed out; using raster fallback',
      );
    }
    useNative = diff.pass;
    diffPixelRatio = diff.diffPixelRatio;
  }

  const preservedNativeAfterDiff = !useNative
    && result.preserveNativeOnRasterFallback
    && result.shapes.length > 0;
  if (preservedNativeAfterDiff) {
    useNative = true;
  }

  if (useNative) {
    for (const shape of result.shapes) {
      builder.appendShape(shape);
    }
    // Deferred text boxes (e.g. pill labels) flush in the text band so they
    // paint above all component shapes, including their own backgrounds.
    for (const tb of result.deferredTextBoxes ?? []) {
      builder.appendTextBox(tb.bounds, tb.options);
    }
    const decision: LayerDecision = {
      layerId,
      typeHint: 'solid-rect',
      path: spec.rootSelector,
      outcome: 'native',
      reason: preservedNativeAfterDiff ? 'preserved editable native output after diff mismatch' : undefined,
      diffPixelRatio,
    };
    decisions.push(decision);
    options.onLayerDecision?.(decision);
  }

  if (!useNative) {
    if (result.textExclusions?.length) {
      options.stageCapture?.invalidate();
      await hideComponentTextForRaster(page, result.textExclusions);
    }
    const decision: LayerDecision = {
      layerId,
      typeHint: 'complex',
      path: spec.rootSelector,
      outcome: 'raster',
      reason: !useNative
        ? (result.shapes.length === 0 ? 'no native mapper output' : 'diff mismatch')
        : 'hybrid raster subtree',
      diffPixelRatio: useNative ? undefined : diffPixelRatio,
    };
    decisions.push(decision);
    options.onLayerDecision?.(decision);
    try {
      const iconOnly = !result.textExclusions?.length;
      const png = await captureLayerRasterAdaptive(page, syntheticLayer, measureResult, {
        iconOnly,
        nativeCoversVisuals: false,
        excludeText: false,
        stageCapture: options.stageCapture,
      });
      if (!png) {
        getLogger().child({ component: 'assemble', selector: spec.rootSelector }).debug(
          {},
          'component raster skipped: clip empty after text exclusion',
        );
      } else {
        await builder.appendPicture(
          png,
          boundsFromPx(spec.bounds.x, spec.bounds.y, spec.bounds.w, spec.bounds.h),
          `Component ${spec.rootSelector}`,
        );
      }
    } catch (err) {
      getLogger().child({ component: 'assemble', selector: spec.rootSelector }).warn(
        { err: (err as Error).message },
        'component raster capture skipped',
      );
    }
  }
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
  // Capture slider rail geometry up front, before the text measurement / exclusion
  // passes mutate the DOM. collectSliders compensates for the deck-contract
  // sanitizer (which strips the `.cfield` `<label>` rows the convert page loads),
  // re-placing each rail where the unsanitized browser diff target paints it.
  const sliders = await collectSliders(page);

  await clearMeasuredMarkers(page);
  const measureResult = await measureSlideText(page);
  await applyTextExclusion(page, measureResult);

  const selfCreatedWorkDir = options.workDir === undefined;
  const workDir = options.workDir ?? await fs.mkdtemp(path.join(os.tmpdir(), 'html2pptx-layer-'));
  const decisions: LayerDecision[] = [];
  const stageCapture = options.stageCapture ?? new StageCapture();
  const slideOptions: ConvertSlideOptions = { ...options, stageCapture };
  // applyTextExclusion already ran above; skip the redundant per-layer DOM walk.
  const captureOptions = { stageCapture, excludeText: false };

  try {

  const componentSpecs = await discoverComponents(page);
  const excludeSelectors = selectorsForSpecs(componentSpecs);

  // Decompose and append generic layers first so the slide-root background sits
  // at the BOTTOM of the z-order. Components are appended afterwards (on top).
  // Previously components were appended before the root background, so the opaque
  // full-slide root rect painted over them — blanking dark child elements (e.g.
  // the "KEY TAKEAWAY" bar) and hiding component card fills behind a white rect.
  const layers = await decomposeLayers(page, { excludeUnderSelectors: excludeSelectors });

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
      const original = await readOriginalImageBytes(page, layer);
      const png = original ?? await captureLayerRaster(page, layer, measureResult, captureOptions);
      await builder.appendPicture(png, boundsFromPx(layer.bounds.x, layer.bounds.y, layer.bounds.width, layer.bounds.height), `Raster ${layer.id}`);
      continue;
    }

    const shapeId = builder.getIdAllocator().allocate();
    const fragment = tryBuildNativeFragment(layer, shapeId, () => builder.getIdAllocator().allocate());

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
      const original = await readOriginalImageBytes(page, layer);
      const png = original ?? await captureLayerRaster(page, layer, measureResult, captureOptions);
      await builder.appendPicture(png, boundsFromPx(layer.bounds.x, layer.bounds.y, layer.bounds.width, layer.bounds.height), `Raster ${layer.id}`);
      continue;
    }

    const diff = await diffNativeFragment(page, layer, fragment, path.join(workDir, `layer-${layer.id}`), slideOptions);

    if (diff.timedOut) {
      getLogger().child({ component: 'assemble', layer: layer.id, path: layer.path }).warn(
        {},
        'per-layer diff timed out; using raster fallback',
      );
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
      for (const shape of fragment) builder.appendShape(shape);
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
    const png = await captureLayerRaster(page, layer, measureResult, captureOptions);
    await builder.appendPicture(png, boundsFromPx(layer.bounds.x, layer.bounds.y, layer.bounds.width, layer.bounds.height), `Raster ${layer.id}`);
  }

    // Paint enclosing components beneath the components they contain. A container
    // (e.g. a `.quad`/`.calc` grid that draws opaque card fills) is often
    // discovered after a component nested inside it (e.g. a `.tile-ic` icon or a
    // `.calc-tag` pill, each rasterized/drawn as its own shape); appended in
    // discovery order the container's fill would paint over and hide the nested
    // component. Ordering containers first (lower z) lets the nested ones paint on
    // top — the same back-to-front invariant the generic layer band already holds.
    const orderedSpecs = orderComponentsForPaint(componentSpecs);
    let componentLayerId = 10_000;
    for (const spec of orderedSpecs) {
      if (!matchComponent(spec)) continue;
      await processComponent(
        page,
        spec,
        builder,
        measureResult,
        workDir,
        slideOptions,
        decisions,
        componentLayerId++,
      );
    }

    // Recover legend swatch colour boxes that the text-exclusion pass hid along
    // with their measured legend, and paint them above the component rasters.
    emitLegendSwatches(builder, await discoverLegendSwatches(page));

    // Paint native rail + thumb for any range sliders. The `.calc` mapper draws
    // the calculator's cards and result bars natively but never these
    // `input[type=range]` sub-controls, so the rails and thumbs were dropped.
    // Reconstructing them from the measured DOM geometry restores the column.
    emitSliders(builder, sliders);

    appendTextRuns(builder, measureResult);

    return { layers, measureResult, decisions };
  } finally {
    if (selfCreatedWorkDir) {
      await fs.rm(workDir, { recursive: true, force: true }).catch(() => undefined);
    }
  }
}
