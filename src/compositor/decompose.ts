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

      // A card drawn as "white fill + 1px grey border" loses all definition when
      // only the fill is emitted - the border IS the card. Capture a uniform
      // border so the shape can carry an a:ln stroke.
      const bw = parseFloat(cs.borderTopWidth) || 0;
      const uniformBorder =
        bw > 0 &&
        cs.borderTopStyle !== 'none' &&
        cs.borderTopWidth === cs.borderRightWidth &&
        cs.borderTopWidth === cs.borderBottomWidth &&
        cs.borderTopWidth === cs.borderLeftWidth &&
        cs.borderTopColor === cs.borderRightColor &&
        cs.borderTopColor === cs.borderBottomColor &&
        cs.borderTopColor === cs.borderLeftColor;

      // A single-side accent border (callout pattern: `border-left: 3px solid
      // blue`, other sides none) is a deliberate visual element - capture it so
      // the native mapper can paint it as a thin bar instead of dropping it.
      const sides = [
        { side: 'top' as const, width: parseFloat(cs.borderTopWidth) || 0, style: cs.borderTopStyle, color: cs.borderTopColor },
        { side: 'right' as const, width: parseFloat(cs.borderRightWidth) || 0, style: cs.borderRightStyle, color: cs.borderRightColor },
        { side: 'bottom' as const, width: parseFloat(cs.borderBottomWidth) || 0, style: cs.borderBottomStyle, color: cs.borderBottomColor },
        { side: 'left' as const, width: parseFloat(cs.borderLeftWidth) || 0, style: cs.borderLeftStyle, color: cs.borderLeftColor },
      ];
      const visibleSides = sides.filter(
        (s) => s.width > 0 && s.style !== 'none' && !isTransparentColor(s.color),
      );
      // Two shapes of accent border, both deliberate design:
      //  - one visible side only  ("border-left: 3px solid blue", rest none)
      //  - a thin outline PLUS one thicker, brighter edge  ("border: 1px solid
      //    line; border-left: 4px solid accent") - the standard callout. The
      //    second case has four visible sides, so a "single visible side" test
      //    misses it and the bar that defines the component disappears.
      const thickest = visibleSides.reduce(
        (a, b) => (b.width > a.width ? b : a),
        visibleSides[0] ?? { width: 0, side: 'left' as const, color: '', style: 'none' },
      );
      const others = visibleSides.filter((s) => s !== thickest);
      const standsOut =
        visibleSides.length > 0 &&
        thickest.width > 0 &&
        (others.length === 0 || others.every((s) => thickest.width > s.width + 0.5));
      const accentBorder = standsOut && !(uniformBorder && others.length > 0)
        ? { side: thickest.side, widthPx: thickest.width, color: thickest.color }
        : undefined;

      return {
        backgroundColor: cs.backgroundColor,
        backgroundImage: cs.backgroundImage,
        ...(uniformBorder ? { borderWidthPx: bw, borderColor: cs.borderTopColor } : {}),
        ...(accentBorder ? { accentBorder } : {}),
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
      typeHintOverride?: LayerTypeHint,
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
        typeHint: typeHintOverride ?? classifyType(styles),
        styles,
        tagName: pseudo ? `${el.tagName.toLowerCase()}${pseudo}` : el.tagName.toLowerCase(),
        path: pseudo ? `${cssPath(el)}${pseudo}` : cssPath(el),
        sourceSelector,
        pseudo,
      });
    };

    /** Elements whose content is intrinsic rather than CSS-painted. */
    const REPLACED_TAGS = new Set(['img', 'svg', 'canvas', 'video', 'picture']);

    const considerElement = (el: Element): void => {
      if (isInsideComponent(el)) return;

      // Replaced elements paint INTRINSIC content (a bitmap, a vector document, a
      // canvas surface) rather than a CSS background, so they satisfy neither
      // hasVisualFill nor hasVisualShadow and would never be emitted as a layer at
      // all. The effect is that every diagram and image outside the component
      // catalog silently vanishes from the export: `<img>` appearing in
      // DIAGRAM_TAGS downstream never helps, because no layer is ever created for
      // the raster stage to classify. Emit them as raster candidates —
      // classifyType() returns 'complex' for them (no fill), which routes to
      // raster — and do not descend, since their children are not CSS-painted.
      // Catalog components (e.g. `svg.radar`) return above via isInsideComponent,
      // so their existing mapper path is unchanged.
      if (REPLACED_TAGS.has(el.localName)) {
        const replacedStyles = readStyles(el);
        if (replacedStyles) emitLayer(el, replacedStyles);
        return;
      }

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
        // A leaf's decorative pseudo-elements are NOT its text content: bullet
        // markers on <li>, the accent square before a kicker, the rule above a
        // column heading, legend colour swatches. Returning without emitting them
        // dropped every one of those from the export, leaving bullet lists with no
        // bullets and legends with no colour keys. Emit them as their own layers.
        let droppedInFlowPseudo = false;
        for (const pseudo of ['::before', '::after'] as const) {
          // ignoreExclusionHiding: the text stage sets visibility:hidden on every
          // measured text element, and a pseudo inherits it - without this the
          // marker reads as hidden and no layer is emitted.
          const pseudoStyles = readStyles(el, pseudo, { ignoreExclusionHiding: true });
          if (!pseudoStyles) continue;
          if (!hasVisualFill(pseudoStyles) && !hasVisualShadow(pseudoStyles)) continue;
          // Only absolutely-positioned pseudos have a derivable box: pseudoBounds
          // reads left/top/width/height, which are `auto` for an in-flow or flex
          // marker. Emitting those anyway falls back to the PARENT's rect, painting
          // the marker across its own text (the rule before a column heading).
          // Absolute markers (list bullets, accent squares) resolve exactly.
          const pseudoPosition = getComputedStyle(el, pseudo).position;
          if (pseudoPosition !== 'absolute' && pseudoPosition !== 'fixed') {
            droppedInFlowPseudo = true;
            continue;
          }
          emitLayer(el, pseudoStyles, pseudo);
        }
        // An in-flow marker (a flex kicker square, the hairline rule that fills
        // the rest of the row) has no derivable box of its own, so it cannot be
        // emitted as a shape — but skipping it entirely erased the ink from the
        // export. Raster the leaf's whole box instead: text is already excluded
        // from rasters, so the capture carries exactly the decorative pixels.
        // Chrome-less leaves only; a filled or shadowed leaf already painted its
        // box natively above and a raster on top would double-paint it.
        if (
          droppedInFlowPseudo &&
          leafStyles &&
          !hasVisualFill(leafStyles) &&
          !hasVisualShadow(leafStyles)
        ) {
          emitLayer(el, leafStyles, undefined, 'complex');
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
