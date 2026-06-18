import type { Page } from 'playwright';

/** Minimum bbox dimension (px) for a measurable text run */
export const MEASURE_MIN_SIZE_PX = 2;

/** Skip text with alpha below this threshold */
export const MIN_TEXT_ALPHA = 0.05;

export interface TextRun {
  t: string;
  x: number;
  y: number;
  w: number;
  h: number;
  size: number;
  weight: string;
  color: string;
  align: string;
  transform: string;
  /** Computed CSS letter-spacing ('normal' or a px string, e.g. '0.32px'). */
  letterSpacing?: string;
  fontFamily?: string;
  tag?: string;
  /** Maps to data-html2pptx-measured on the source DOM element */
  idx?: number;
}

export interface MeasureResult {
  sw: number;
  sh: number;
  runs: TextRun[];
}

export interface MeasureOptions {
  minSize?: number;
  minAlpha?: number;
}

/**
 * Remove all `data-html2pptx-measured` markers left by a prior slide's measurement.
 *
 * Hash-nav keeps the DOM alive across slides, so these attributes accumulate;
 * without clearing them, `applyTextExclusion` would later hide stale prior-slide
 * nodes. Call this at the start of each slide's processing, before measuring.
 */
export async function clearMeasuredMarkers(page: Page): Promise<void> {
  await page.evaluate(() => {
    document.querySelectorAll('[data-html2pptx-measured]').forEach((el) => {
      el.removeAttribute('data-html2pptx-measured');
    });
  });
}

/** Measure all visible text runs on the current slide via Playwright. */
export async function measureSlideText(
  page: Page,
  options: MeasureOptions = {},
): Promise<MeasureResult> {
  const minSize = options.minSize ?? MEASURE_MIN_SIZE_PX;
  const minAlpha = options.minAlpha ?? MIN_TEXT_ALPHA;

  return page.evaluate(
    ({ minSize: minPx, minAlpha: minA }) => {
      const stage = document.getElementById('stage');
      if (!stage) throw new Error('#stage not found');
      const sr = stage.getBoundingClientRect();
      const root = document.querySelector('.slide.current') ?? document.querySelector('.slide');
      if (!root) return { sw: sr.width, sh: sr.height, runs: [] };

      const directText = (el: Element): boolean => {
        for (let i = 0; i < el.childNodes.length; i += 1) {
          const n = el.childNodes[i];
          if (n.nodeType === 3 && n.textContent?.trim()) return true;
        }
        return false;
      };

      const parseAlpha = (color: string): number => {
        const m = color.match(/rgba?\(([^)]+)\)/);
        if (!m) return 1;
        const parts = m[1].split(',').map((v) => v.trim());
        return parts.length >= 4 ? parseFloat(parts[3]) : 1;
      };

      const isHidden = (cs: CSSStyleDeclaration): boolean =>
        cs.visibility === 'hidden' || cs.display === 'none' || parseFloat(cs.opacity) < minA;

      const isLeafTextElement = (el: Element): boolean => {
        const tag = el.tagName;
        if (tag === 'SCRIPT' || tag === 'STYLE') return false;
        const text = el.textContent?.replace(/\s+/g, ' ').trim() ?? '';
        if (!text) return false;
        if (
          el.closest('table.data-table th, table.data-table td')
          && (
            el.classList.contains('tag')
            || el.classList.contains('phase-tag')
            || el.classList.contains('calc-tag')
          )
        ) {
          return false;
        }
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

      const runs: Array<{
        t: string; x: number; y: number; w: number; h: number;
        size: number; weight: string; color: string; align: string; transform: string;
        letterSpacing?: string; fontFamily?: string; tag?: string; idx?: number;
      }> = [];
      let runIdx = 0;

      const measureElement = (el: Element): void => {
        const rect = el.getBoundingClientRect();
        if (rect.width < minPx || rect.height < minPx) return;
        const cs = getComputedStyle(el);
        if (isHidden(cs)) return;
        const color = el.localName === 'text'
          ? (cs.fill && cs.fill !== 'none' ? cs.fill : cs.color)
          : cs.color;
        if (parseAlpha(color) < minA) return;
        const svgAnchor = el.localName === 'text'
          ? ((el as SVGTextElement).getAttribute('text-anchor') || (cs as unknown as { textAnchor?: string }).textAnchor)
          : undefined;
        const align = svgAnchor === 'middle'
          ? 'center'
          : svgAnchor === 'end'
            ? 'right'
            : cs.textAlign;

        el.setAttribute('data-html2pptx-measured', String(runIdx));
        runs.push({
          t: el.textContent?.replace(/\s+/g, ' ').trim() ?? '',
          x: rect.left - sr.left,
          y: rect.top - sr.top,
          w: rect.width,
          h: rect.height,
          size: parseFloat(cs.fontSize),
          weight: cs.fontWeight,
          color,
          align,
          transform: cs.textTransform,
          letterSpacing: cs.letterSpacing,
          fontFamily: cs.fontFamily,
          tag: el.localName,
          idx: runIdx,
        });
        runIdx += 1;
      };

      root.querySelectorAll('*').forEach((el) => {
        if (isLeafTextElement(el)) measureElement(el);
      });
      root.querySelectorAll('text').forEach((el) => {
        if (!el.hasAttribute('data-html2pptx-measured') && isLeafTextElement(el)) {
          measureElement(el);
        }
      });

      return { sw: sr.width, sh: sr.height, runs };
    },
    { minSize, minAlpha },
  );
}
