import type { Page } from 'playwright';
import { MIN_LAYER_SIZE_PX, type Layer, type LayerBounds, type LayerStyles, type LayerTypeHint } from './layer.js';

export interface DecomposeOptions {
  minSize?: number;
}

interface RawLayer {
  bounds: LayerBounds;
  zIndex: number;
  paintOrder: number;
  typeHint: LayerTypeHint;
  styles: LayerStyles;
  tagName: string;
  path: string;
}

/** Walk `.slide.current` DOM and emit visual layers back→front. */
export async function decomposeLayers(page: Page, options: DecomposeOptions = {}): Promise<Layer[]> {
  const minSize = options.minSize ?? MIN_LAYER_SIZE_PX;

  const raw = await page.evaluate((minPx) => {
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

    const readStyles = (el: Element, pseudo?: string): LayerStyles | null => {
      const cs = pseudo ? getComputedStyle(el, pseudo) : getComputedStyle(el);
      if (cs.display === 'none' || cs.visibility === 'hidden' || parseFloat(cs.opacity) < 0.05) {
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

    const mergeStyles = (base: LayerStyles, extra: LayerStyles): LayerStyles => ({
      backgroundColor: hasVisualFill(extra) && !extra.backgroundImage.includes('gradient')
        ? extra.backgroundColor
        : base.backgroundColor,
      backgroundImage: extra.backgroundImage !== 'none' ? extra.backgroundImage : base.backgroundImage,
      borderTopLeftRadius: extra.borderTopLeftRadius !== '0px' ? extra.borderTopLeftRadius : base.borderTopLeftRadius,
      borderTopRightRadius: extra.borderTopRightRadius !== '0px' ? extra.borderTopRightRadius : base.borderTopRightRadius,
      borderBottomLeftRadius: extra.borderBottomLeftRadius !== '0px' ? extra.borderBottomLeftRadius : base.borderBottomLeftRadius,
      borderBottomRightRadius: extra.borderBottomRightRadius !== '0px' ? extra.borderBottomRightRadius : base.borderBottomRightRadius,
      boxShadow: extra.boxShadow !== 'none' ? extra.boxShadow : base.boxShadow,
      opacity: Math.min(base.opacity, extra.opacity),
    });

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

    const considerElement = (el: Element, pseudo?: '::before' | '::after'): void => {
      if (!pseudo && isLeafTextElement(el)) return;

      const styles = readStyles(el, pseudo);
      if (!styles) return;
      if (!hasVisualFill(styles) && !hasVisualShadow(styles)) return;

      const rect = pseudo
        ? (() => {
            const r = el.getBoundingClientRect();
            return r;
          })()
        : el.getBoundingClientRect();

      const width = rect.width;
      const height = rect.height;
      if (width < minPx || height < minPx) return;

      const cs = pseudo ? getComputedStyle(el, pseudo) : getComputedStyle(el);
      const zIndex = cs.zIndex === 'auto' ? 0 : parseInt(cs.zIndex, 10) || 0;

      let merged = styles;
      if (!pseudo) {
        const before = readStyles(el, '::before');
        const after = readStyles(el, '::after');
        if (before && (hasVisualFill(before) || hasVisualShadow(before))) {
          merged = mergeStyles(merged, before);
        }
        if (after && (hasVisualFill(after) || hasVisualShadow(after))) {
          merged = mergeStyles(merged, after);
        }
      }

      layers.push({
        bounds: {
          x: rect.left - stageRect.left,
          y: rect.top - stageRect.top,
          width,
          height,
        },
        zIndex,
        paintOrder: paintOrder++,
        typeHint: classifyType(merged),
        styles: merged,
        tagName: pseudo ? `${el.tagName.toLowerCase()}${pseudo}` : el.tagName.toLowerCase(),
        path: pseudo ? `${cssPath(el)}${pseudo}` : cssPath(el),
      });
    };

    root.querySelectorAll('*').forEach((el) => {
      considerElement(el);
    });

    // Slide root itself may carry background
    considerElement(root);

    layers.sort((a, b) => {
      if (a.zIndex !== b.zIndex) return a.zIndex - b.zIndex;
      return a.paintOrder - b.paintOrder;
    });

    return layers;
  }, minSize);

  return raw.map((layer, index) => ({
    id: index,
    bounds: layer.bounds,
    zIndex: layer.zIndex,
    typeHint: layer.typeHint,
    styles: layer.styles,
    tagName: layer.tagName,
    path: layer.path,
  }));
}
