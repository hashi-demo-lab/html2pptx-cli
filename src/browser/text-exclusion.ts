import type { Page } from 'playwright';
import { INJECTED_CONTENT_CLASS } from '../text/content-inject.js';
import type { MeasureResult } from '../text/measure.js';

export interface ClipBounds {
  x: number;
  y: number;
  width: number;
  height: number;
}

/**
 * Hide measured text and injected content spans before raster capture (KTD14).
 * Uses visibility:hidden to preserve layout; called after measurement, before U5 raster.
 */
export async function applyTextExclusion(page: Page, _result?: MeasureResult): Promise<void> {
  await page.evaluate((injectedClass) => {
    document.querySelectorAll('[data-html2pptx-measured]').forEach((el) => {
      (el as HTMLElement).style.visibility = 'hidden';
    });
    document.querySelectorAll(`.${injectedClass}`).forEach((el) => {
      (el as HTMLElement).style.visibility = 'hidden';
    });
    document.querySelectorAll('text[data-html2pptx-measured]').forEach((el) => {
      (el as SVGTextElement).style.visibility = 'hidden';
    });
  }, INJECTED_CONTENT_CLASS);
}

/** Restore measured / injected text visibility after a temporary exclusion bypass. */
export async function revertTextExclusion(page: Page): Promise<void> {
  await page.evaluate((injectedClass) => {
    document.querySelectorAll('[data-html2pptx-measured]').forEach((el) => {
      (el as HTMLElement).style.visibility = '';
    });
    document.querySelectorAll(`.${injectedClass}`).forEach((el) => {
      (el as HTMLElement).style.visibility = '';
    });
    document.querySelectorAll('text[data-html2pptx-measured]').forEach((el) => {
      (el as SVGTextElement).style.visibility = '';
    });
  }, INJECTED_CONTENT_CLASS);
}

/**
 * Whether a clip region still has non-text paint after current exclusion state.
 * Used to avoid warn-skipping hybrid rasters when text exclusion empties the clip.
 */
export async function clipHasVisibleContent(
  page: Page,
  bounds: ClipBounds,
  options: { ignoreTextExclusion?: boolean } = {},
): Promise<boolean> {
  return page.evaluate(
    ({ bounds: clip, ignoreTextExclusion, injectedClass }) => {
      const stage = document.getElementById('stage');
      if (!stage) return false;

      const parseAlpha = (color: string): number => {
        if (!color || color === 'transparent' || color === 'none') return 0;
        const m = color.match(/rgba?\(([^)]+)\)/);
        if (!m) return 1;
        const parts = m[1].split(',').map((v) => v.trim());
        return parts.length >= 4 ? parseFloat(parts[3]) : 1;
      };

      const isExcludedText = (el: Element): boolean => {
        if (ignoreTextExclusion) return false;
        if (el.localName === 'text') return true;
        if ((el as HTMLElement).hasAttribute?.('data-html2pptx-measured')) return true;
        return el.classList?.contains(injectedClass) ?? false;
      };

      const hasVisiblePaint = (el: Element, cs: CSSStyleDeclaration): boolean => {
        if (cs.visibility === 'hidden' || cs.display === 'none') return false;
        if (parseFloat(cs.opacity) < 0.05) return false;
        if (isExcludedText(el)) return false;

        if (
          el.querySelector(
            'svg path,svg circle,svg rect,svg line,svg polyline,svg polygon,svg ellipse,svg use',
          )
        ) {
          return true;
        }

        const tag = el.tagName;
        if (tag === 'IMG' || tag === 'VIDEO' || tag === 'CANVAS') return true;
        if (tag === 'SVG') {
          return el.querySelector('path,circle,rect,line,polyline,polygon,ellipse,use') !== null;
        }
        if (['PATH', 'CIRCLE', 'RECT', 'LINE', 'POLYLINE', 'POLYGON', 'ELLIPSE', 'USE'].includes(tag)) {
          const fill = cs.fill || (el as SVGElement).getAttribute('fill') || 'none';
          const stroke = cs.stroke || (el as SVGElement).getAttribute('stroke') || 'none';
          if (fill !== 'none' && parseAlpha(fill) > 0.05) return true;
          if (stroke !== 'none' && parseAlpha(stroke) > 0.05) return true;
          return true;
        }

        const bg = cs.backgroundColor;
        if (bg && bg !== 'transparent' && bg !== 'rgba(0, 0, 0, 0)' && parseAlpha(bg) > 0.05) {
          return true;
        }
        if (cs.backgroundImage && cs.backgroundImage !== 'none') return true;
        if (parseFloat(cs.borderTopWidth) > 0 && cs.borderTopStyle !== 'none') {
          if (parseAlpha(cs.borderTopColor) > 0.05) return true;
        }
        if (cs.boxShadow && cs.boxShadow !== 'none') return true;
        return false;
      };

      const stageRect = stage.getBoundingClientRect();
      const left = stageRect.left + clip.x;
      const top = stageRect.top + clip.y;
      const right = left + clip.width;
      const bottom = top + clip.height;

      const samplePoints: Array<[number, number]> = [
        [left + clip.width / 2, top + clip.height / 2],
        [left + 1, top + 1],
        [right - 1, top + 1],
        [left + 1, bottom - 1],
        [right - 1, bottom - 1],
      ];

      for (const [x, y] of samplePoints) {
        for (const el of Array.from(document.elementsFromPoint(x, y))) {
          if (!stage.contains(el) || el === stage) continue;
          if (hasVisiblePaint(el, getComputedStyle(el))) return true;
        }
      }

      for (const el of Array.from(stage.querySelectorAll('*'))) {
        const rect = el.getBoundingClientRect();
        if (rect.right <= left || rect.left >= right || rect.bottom <= top || rect.top >= bottom) {
          continue;
        }
        if (hasVisiblePaint(el, getComputedStyle(el))) return true;
      }

      return false;
    },
    { bounds, ignoreTextExclusion: options.ignoreTextExclusion ?? false, injectedClass: INJECTED_CONTENT_CLASS },
  );
}

/** Whether measured / injected text nodes are hidden (layout preserved). */
export async function isTextExcluded(page: Page): Promise<boolean> {
  return page.evaluate((injectedClass) => {
    const nodes = Array.from(document.querySelectorAll('[data-html2pptx-measured]'))
      .concat(Array.from(document.querySelectorAll(`.${injectedClass}`)));
    if (nodes.length === 0) return true;
    return nodes.every((el) => getComputedStyle(el).visibility === 'hidden');
  }, INJECTED_CONTENT_CLASS);
}
