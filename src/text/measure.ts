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
        // A `.tl-node` phase marker (timeline) is a flex-centered digit inside a
        // ring. Measured generically it gets the FULL 28x28 node box with the
        // node's own (left) text-align, so the digit paints top-left of the ring
        // instead of centered. The timeline mapper owns the digit, drawing it as
        // a centered text box over the ring, so skip it here (mirrors the `.tag`
        // family above, which the table mapper owns).
        if (el.classList.contains('tl-node')) {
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

      /** Per-visual-line text + bounding rect for an element's text. */
      type LineSpan = { t: string; rect: { left: number; top: number; width: number; height: number } };

      /**
       * Split a leaf element's text into one entry per visual line.
       *
       * Walks every descendant text node character-by-character with a Range,
       * grouping characters by the `top` of their client rect. This captures
       * both hard breaks (<br>, which start a new top) and soft wraps, so a
       * title like `AI Readiness<br>Assessment` yields two lines positioned at
       * their own rects rather than one collapsed run. Whitespace-only gaps
       * between words are attributed to the line of the preceding character.
       */
      const lineSpansForElement = (el: Element): LineSpan[] => {
        const doc = el.ownerDocument;
        const walker = doc.createTreeWalker(el, NodeFilter.SHOW_TEXT);
        const range = doc.createRange();
        const lines: Array<{
          text: string; top: number; bottom: number; left: number; right: number;
        }> = [];
        const EPS = 1; // px tolerance for grouping characters onto the same line

        for (let node = walker.nextNode(); node; node = walker.nextNode()) {
          const data = node.nodeValue ?? '';
          for (let i = 0; i < data.length; i += 1) {
            range.setStart(node, i);
            range.setEnd(node, i + 1);
            const rects = range.getClientRects();
            if (rects.length === 0) continue;
            const r = rects[0];
            if (r.width === 0 && r.height === 0) continue;
            const ch = data[i];
            const last = lines[lines.length - 1];
            // New line when the character's top jumps below the current line.
            if (!last || r.top > last.top + EPS) {
              lines.push({ text: ch, top: r.top, bottom: r.bottom, left: r.left, right: r.right });
            } else {
              last.text += ch;
              last.left = Math.min(last.left, r.left);
              last.right = Math.max(last.right, r.right);
              last.bottom = Math.max(last.bottom, r.bottom);
            }
          }
        }

        return lines
          .map((l) => ({
            t: l.text.replace(/\s+/g, ' ').trim(),
            rect: { left: l.left, top: l.top, width: l.right - l.left, height: l.bottom - l.top },
          }))
          .filter((l) => l.t.length > 0);
      };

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

        // SVG <text> positions per glyph; never line-split it. For HTML leaves,
        // emit one run per visual line so <br>/wraps survive (each line becomes
        // its own text box at the right y). Single-line text keeps the element's
        // own bounding rect, so behavior there is unchanged.
        let spans: LineSpan[];
        if (el.localName === 'text') {
          spans = [];
        } else {
          spans = lineSpansForElement(el);
        }
        const useLineSpans = spans.length > 1;

        const emit = (t: string, x: number, y: number, w: number, h: number): void => {
          if (w < minPx || h < minPx) return;
          runs.push({
            t,
            x,
            y,
            w,
            h,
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
          el.setAttribute('data-html2pptx-measured', String(runIdx));
          runIdx += 1;
        };

        if (useLineSpans) {
          for (const span of spans) {
            emit(
              span.t,
              span.rect.left - sr.left,
              span.rect.top - sr.top,
              span.rect.width,
              span.rect.height,
            );
          }
        } else {
          emit(
            el.textContent?.replace(/\s+/g, ' ').trim() ?? '',
            rect.left - sr.left,
            rect.top - sr.top,
            rect.width,
            rect.height,
          );
        }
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
