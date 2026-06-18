import type { Page } from 'playwright';
import { COMPONENT_REGISTRY, type ComponentSpec } from './component-registry.js';

/** CSS selectors for catalog component roots on the active slide. */
export const COMPONENT_ROOT_SELECTORS = [
  'table.data-table',
  'table.matrix',
  'svg.radar',
  '.tile-ic',
  '.timeline',
  '.tag',
  '.phase-tag',
  '.calc-tag',
  '.quad',
  '.guard-grid',
  '.score-row',
  '.gap-map',
  '.process-flow',
  '.roadmap-grid',
  '.stat-cols',
  '.benefit-cols',
  '.next-cols',
  '.calc',
] as const;

/** Discover catalog component roots on `.slide.current` (bounds relative to #stage). */
export async function discoverComponents(page: Page): Promise<ComponentSpec[]> {
  const selectors = [...COMPONENT_ROOT_SELECTORS];
  return page.evaluate((sels) => {
    const slide = document.querySelector('.slide.current');
    const stage = document.getElementById('stage');
    if (!slide || !stage) return [] as Array<{
      id: string;
      rootSelector: string;
      bounds: { x: number; y: number; w: number; h: number };
      classes: string[];
      tagName: string;
      dataName?: string;
    }>;

    const stageRect = stage.getBoundingClientRect();
    const slideEl = slide as HTMLElement;
    const dataName = slideEl.dataset.name;
    const specs: Array<{
      id: string;
      rootSelector: string;
      bounds: { x: number; y: number; w: number; h: number };
      classes: string[];
      tagName: string;
      dataName?: string;
    }> = [];

    for (const sel of sels) {
      const nodes = slide.querySelectorAll(sel);
      nodes.forEach((el, idx) => {
        const rect = el.getBoundingClientRect();
        if (rect.width < 2 || rect.height < 2) return;
        specs.push({
          id: `${sel}-${idx}`,
          rootSelector: sel,
          bounds: {
            x: rect.left - stageRect.left,
            y: rect.top - stageRect.top,
            w: rect.width,
            h: rect.height,
          },
          classes: Array.from(el.classList),
          tagName: el.tagName,
          dataName,
        });
      });
    }
    return specs;
  }, selectors);
}

/** Selectors for component roots that matched the registry (used to skip generic decompose). */
export function selectorsForSpecs(specs: ComponentSpec[]): string[] {
  const selectors = new Set<string>();
  for (const spec of specs) {
    if (COMPONENT_REGISTRY.some((entry) => {
      if (entry.tagName && entry.tagName !== spec.tagName.toUpperCase()) return false;
      const pattern = entry.classPattern;
      if (pattern instanceof RegExp) {
        return spec.classes.some((c) => pattern.test(c));
      }
      return spec.classes.includes(pattern);
    })) {
      selectors.add(spec.rootSelector);
    }
  }
  return [...selectors];
}
