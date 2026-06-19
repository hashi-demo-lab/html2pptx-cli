import type { Page } from 'playwright';
import { MIN_LAYER_SIZE_PX, type Layer, type LayerBounds, type LayerStyles, type LayerTypeHint } from './layer.js';

export interface DecomposeOptions {
  minSize?: number;
  /** Skip generic layers inside matched component subtrees (handled by component mappers). */
  excludeUnderSelectors?: string[];
}

interface RawLayer {
  bounds: LayerBounds;
  zIndex: number;
  paintOrder: number;
  typeHint: LayerTypeHint;
  styles: LayerStyles;
  tagName: string;
  path: string;
  sourceSelector?: string;
  pseudo?: '::before' | '::after';
}

/** Walk `.slide.current` DOM and emit visual layers back→front. */
export async function decomposeLayers(page: Page, options: DecomposeOptions = {}): Promise<Layer[]> {
  const minSize = options.minSize ?? MIN_LAYER_SIZE_PX;
  const excludeUnderSelectors = options.excludeUnderSelectors ?? [];

  const raw = await page.evaluate(({ minPx, excludeSels }) => {
    // Stale layer-source markers from previously-converted slides linger in the
    // DOM (the deck keeps every slide mounted). Generated ids restart at 0 each
    // decompose, so without clearing, a selector like
    // [data-html2pptx-layer-source="html2pptx-layer-0"] resolves to an earlier
    // slide's element in document order — and the raster capture then hides the
    // wrong slide's layer, blanking dark full-bleed backgrounds to white.
    document
      .querySelectorAll('[data-html2pptx-layer-source]')
      .forEach((el) => el.removeAttribute('data-html2pptx-layer-source'));

    const stage = document.getElementById('stage');
    if (!stage) throw new Error('#stage not found');
    const stageRect = stage.getBoundingClientRect();
    const root = document.querySelector('.slide.current') ?? document.querySelector('.slide');
    if (!root) return [] as RawLayer[];

    const parseAlpha = (color: string): number => {
      const m = color.match(/rgba?\(([^)]+)\)/);
      if (!m) return 1;
      const parts = m[1].split(',').map((v) => v.trim());
      return parts.length >= 4 ? parseFloat(parts[3]) : 1;
    };

    const isTransparentColor = (color: string): boolean => {
      if (!color || color === 'transparent' || color === 'rgba(0, 0, 0, 0)') return true;
      return parseAlpha(color) < 0.05;
    };

    const directText = (el: Element): boolean => {
      for (let i = 0; i < el.childNodes.length; i += 1) {
        const n = el.childNodes[i];
        if (n.nodeType === 3 && n.textContent?.trim()) return true;
      }
      return false;
    };

    const isLeafTextElement = (el: Element): boolean => {
      const tag = el.tagName;
      if (tag === 'SCRIPT' || tag === 'STYLE') return false;
      const text = el.textContent?.replace(/\s+/g, ' ').trim() ?? '';
      if (!text) return false;
      if (tag === 'TH' || tag === 'TD' || tag === 'OUTPUT') return true;
      if (el.localName === 'text') return true;
      if (el.classList.contains('html2pptx-injected')) return true;
      if (!directText(el)) return false;
      const descendants = el.querySelectorAll('*');
      for (let i = 0; i < descendants.length; i += 1) {
        if (directText(descendants[i])) return false;
      }
      return true;
    };

    // The text stage runs before decompose and sets inline `visibility:hidden`
    // on measured/injected text elements to keep their glyphs out of rasters
    // while preserving layout. That hiding is incidental — the element's own box
    // (a badge/pill/callout fill) is still meant to paint. Detect it so a leaf
    // text element's background is not mistaken for a deck-authored hidden node.
    const isTextExclusionHidden = (el: Element): boolean => {
      const inline = (el as HTMLElement).style?.visibility;
      if (inline !== 'hidden') return false;
      return (
        el.hasAttribute('data-html2pptx-measured') ||
        el.classList.contains('html2pptx-injected')
      );
    };

    const readStyles = (
      el: Element,
      pseudo?: string,
      opts?: { ignoreExclusionHiding?: boolean },
    ): LayerStyles | null => {
      const cs = pseudo ? getComputedStyle(el, pseudo) : getComputedStyle(el);
      const hidden =
        cs.visibility === 'hidden' &&
        !(opts?.ignoreExclusionHiding && isTextExclusionHidden(el));
      if (cs.display === 'none' || hidden || parseFloat(cs.opacity) < 0.05) {
        return null;
      }

      return {
        backgroundColor: cs.backgroundColor,
        backgroundImage: cs.backgroundImage,
        borderTopLeftRadius: cs.borderTopLeftRadius,
        borderTopRightRadius: cs.borderTopRightRadius,
        borderBottomLeftRadius: cs.borderBottomLeftRadius,
        borderBottomRightRadius: cs.borderBottomRightRadius,
        boxShadow: cs.boxShadow,
        opacity: parseFloat(cs.opacity),
      };
    };

    const hasVisualFill = (styles: LayerStyles): boolean => {
      const bgImg = styles.backgroundImage;
      if (bgImg && bgImg !== 'none') return true;
      return !isTransparentColor(styles.backgroundColor);
    };

    const hasVisualShadow = (styles: LayerStyles): boolean =>
      Boolean(styles.boxShadow && styles.boxShadow !== 'none');

    const topLevelBgLayers = (bgImg: string): number => {
      if (!bgImg || bgImg === 'none') return 0;
      let depth = 0;
      let layers = 1;
      for (let i = 0; i < bgImg.length; i += 1) {
        const ch = bgImg[i];
        if (ch === '(') depth += 1;
        else if (ch === ')') depth -= 1;
        else if (ch === ',' && depth === 0) layers += 1;
      }
      return layers;
    };

    const classifyType = (styles: LayerStyles): LayerTypeHint => {
      const bgImg = styles.backgroundImage ?? '';
      if (topLevelBgLayers(bgImg) > 1) return 'complex';
      if (bgImg.includes('linear-gradient')) return 'linear-gradient';
      if (bgImg.includes('radial-gradient') || bgImg.includes('conic-gradient')) return 'complex';
      if (hasVisualFill(styles)) return 'solid-rect';
      if (hasVisualShadow(styles)) return 'shadow';
      return 'complex';
    };

    const componentRoots = new Set<Element>();
    for (const sel of excludeSels) {
      root.querySelectorAll(sel).forEach((el) => componentRoots.add(el));
    }

    const isInsideComponent = (el: Element): boolean => {
      for (const compRoot of componentRoots) {
        if (compRoot === el || compRoot.contains(el)) return true;
      }
      return false;
    };

    const cssPath = (el: Element): string => {
      const parts: string[] = [];
      let node: Element | null = el;
      while (node && node !== root) {
        let part = node.tagName.toLowerCase();
        if (node.id) {
          part += `#${node.id}`;
        } else if (node.classList.length > 0) {
          part += `.${Array.from(node.classList).slice(0, 2).join('.')}`;
        }
        parts.unshift(part);
        node = node.parentElement;
      }
      return parts.join(' > ');
    };

    const layers: RawLayer[] = [];
    let paintOrder = 0;
    let layerSourceId = 0;

    const sourceSelectorFor = (el: Element): string => {
      const existing = el.getAttribute('data-html2pptx-layer-source');
      if (existing) return `[data-html2pptx-layer-source="${existing}"]`;
      const id = `html2pptx-layer-${layerSourceId++}`;
      el.setAttribute('data-html2pptx-layer-source', id);
      return `[data-html2pptx-layer-source="${id}"]`;
    };

    const parsePx = (value: string): number | undefined => {
      if (!value || value === 'auto') return undefined;
      const parsed = parseFloat(value);
      return Number.isFinite(parsed) ? parsed : undefined;
    };

    const pseudoBounds = (
      el: Element,
      pseudo: '::before' | '::after',
      cs: CSSStyleDeclaration,
    ): { x: number; y: number; width: number; height: number } => {
      const rect = el.getBoundingClientRect();
      const left = parsePx(cs.left);
      const right = parsePx(cs.right);
      const top = parsePx(cs.top);
      const bottom = parsePx(cs.bottom);
      let width = parsePx(cs.width);
      let height = parsePx(cs.height);

      if (width === undefined && left !== undefined && right !== undefined) {
        width = Math.max(0, rect.width - left - right);
      }
      if (height === undefined && top !== undefined && bottom !== undefined) {
        height = Math.max(0, rect.height - top - bottom);
      }
      width ??= rect.width;
      height ??= rect.height;

      const x = left !== undefined
        ? rect.left + left
        : right !== undefined
          ? rect.right - right - width
          : rect.left;
      const y = top !== undefined
        ? rect.top + top
        : bottom !== undefined
          ? rect.bottom - bottom - height
          : rect.top;

      return {
        x: x - stageRect.left,
        y: y - stageRect.top,
        width,
        height,
      };
    };

    const emitLayer = (
      el: Element,
      styles: LayerStyles,
      pseudo?: '::before' | '::after',
    ): void => {
      const cs = pseudo ? getComputedStyle(el, pseudo) : getComputedStyle(el);
      const bounds = pseudo
        ? pseudoBounds(el, pseudo, cs)
        : (() => {
          const rect = el.getBoundingClientRect();
          return {
            x: rect.left - stageRect.left,
            y: rect.top - stageRect.top,
            width: rect.width,
            height: rect.height,
          };
        })();
      const width = bounds.width;
      const height = bounds.height;
      if (width < minPx || height < minPx) return;

      const zIndex = cs.zIndex === 'auto' ? 0 : parseInt(cs.zIndex, 10) || 0;
      const sourceSelector = sourceSelectorFor(el);

      layers.push({
        bounds,
        zIndex,
        paintOrder: paintOrder++,
        typeHint: classifyType(styles),
        styles,
        tagName: pseudo ? `${el.tagName.toLowerCase()}${pseudo}` : el.tagName.toLowerCase(),
        path: pseudo ? `${cssPath(el)}${pseudo}` : cssPath(el),
        sourceSelector,
        pseudo,
      });
    };

    const considerElement = (el: Element): void => {
      if (isInsideComponent(el)) return;

      // A leaf-text element (a badge, pill, or callout bar whose only child is its
      // own text) is rendered by the text stage as glyphs on a transparent box —
      // its solid background fill is otherwise lost. Emit that fill as a native
      // layer so it paints behind the text, then stop: the element has no child
      // layers to descend into, and its decorative pseudo-elements (e.g. bullet
      // dots) belong to the text content. Skip `complex` fills, which would
      // raster the text region rather than capturing a crisp background.
      if (isLeafTextElement(el)) {
        const leafStyles = readStyles(el, undefined, { ignoreExclusionHiding: true });
        if (
          leafStyles &&
          (hasVisualFill(leafStyles) || hasVisualShadow(leafStyles)) &&
          classifyType(leafStyles) !== 'complex'
        ) {
          emitLayer(el, leafStyles);
        }
        return;
      }

      const baseStyles = readStyles(el);
      let baseRastered = false;
      if (baseStyles && (hasVisualFill(baseStyles) || hasVisualShadow(baseStyles))) {
        emitLayer(el, baseStyles);
        baseRastered = classifyType(baseStyles) === 'complex';
      }

      // The slide root's decorative pseudo-elements (e.g. a hero `::after` ring
      // overlay) are already painted inside the root's full-slide raster, so
      // emitting them as separate layers double-paints them — and they are
      // semi-transparent, so the overlap over-brightens. Keep the root background
      // a single flat image.
      if (el === root && baseRastered) return;

      for (const pseudo of ['::before', '::after'] as const) {
        const pseudoStyles = readStyles(el, pseudo);
        if (pseudoStyles && (hasVisualFill(pseudoStyles) || hasVisualShadow(pseudoStyles))) {
          emitLayer(el, pseudoStyles, pseudo);
        }
      }
    };

    // Slide root background must emit before descendants so it paints behind child layers.
    if (!isInsideComponent(root)) {
      considerElement(root);
    }

    root.querySelectorAll('*').forEach((el) => {
      considerElement(el);
    });

    layers.sort((a, b) => {
      if (a.zIndex !== b.zIndex) return a.zIndex - b.zIndex;
      return a.paintOrder - b.paintOrder;
    });

    return layers;
  }, { minPx: minSize, excludeSels: excludeUnderSelectors });

  return raw.map((layer, index) => ({
    id: index,
    bounds: layer.bounds,
    zIndex: layer.zIndex,
    typeHint: layer.typeHint,
    styles: layer.styles,
    tagName: layer.tagName,
    path: layer.path,
    sourceSelector: layer.sourceSelector,
    pseudo: layer.pseudo,
  }));
}
