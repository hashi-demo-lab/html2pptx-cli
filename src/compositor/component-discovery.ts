import type { Page } from 'playwright';
import { COMPONENT_REGISTRY, matchComponent, type ComponentSpec } from './component-registry.js';

/**
 * Derive CSS selectors from registry entries whose classPattern is a plain string.
 * When a tagName is present, emit `tagname.class`; otherwise `.class`.
 */
function selectorsFromRegistry(): string[] {
  const derived: string[] = [];
  for (const entry of COMPONENT_REGISTRY) {
    if (typeof entry.classPattern === 'string') {
      const tag = entry.tagName ? entry.tagName.toLowerCase() : '';
      derived.push(`${tag}.${entry.classPattern}`);
    }
  }
  return derived;
}

/**
 * Supplement for registry entries whose classPattern is a RegExp and therefore
 * cannot be mechanically converted to a CSS selector. Keep in sync with the
 * regex entries in COMPONENT_REGISTRY (currently: matrix-table, radar-svg, tag-pill).
 */
const REGEX_ENTRY_SELECTORS = [
  'table.matrix',   // matrix-table: /^matrix$/, tagName: 'TABLE'
  'svg.radar',      // radar-svg:    /^radar$/,   tagName: 'SVG'
  '.tag',           // tag-pill:     /^tag$/,      no tagName
] as const;

/** CSS selectors for catalog component roots on the active slide. */
export const COMPONENT_ROOT_SELECTORS: readonly string[] = [
  ...selectorsFromRegistry(),
  ...REGEX_ENTRY_SELECTORS,
];

/** Discover catalog component roots on `.slide.current` (bounds relative to #stage). */
export async function discoverComponents(page: Page): Promise<ComponentSpec[]> {
  const selectors = [...COMPONENT_ROOT_SELECTORS];
  return page.evaluate((sels) => {
    // Stale component-id markers from previously-converted slides linger in the
    // DOM (every slide stays mounted) and restart at 0 each call, so a selector
    // like [data-html2pptx-component-id="html2pptx-component-0"] resolves to an
    // earlier slide's element in document order. The component raster capture
    // then hides/photographs the wrong slide, blanking the real component (its
    // clip ends up empty and the picture is skipped entirely).
    document
      .querySelectorAll('[data-html2pptx-component-id]')
      .forEach((el) => el.removeAttribute('data-html2pptx-component-id'));

    const slide = document.querySelector('.slide.current');
    const stage = document.getElementById('stage');
    if (!slide || !stage) return [] as Array<{
      id: string;
      rootSelector: string;
      sourceSelector: string;
      bounds: { x: number; y: number; w: number; h: number };
      classes: string[];
      tagName: string;
      dataName?: string;
      meta?: Record<string, unknown>;
    }>;

    const stageRect = stage.getBoundingClientRect();
    const slideEl = slide as HTMLElement;
    const dataName = slideEl.dataset.name;
    const relBounds = (rect: DOMRect): { x: number; y: number; w: number; h: number } => ({
      x: rect.left - stageRect.left,
      y: rect.top - stageRect.top,
      w: rect.width,
      h: rect.height,
    });
    const classesFor = (el: Element): string[] => Array.from(el.classList);

    const pseudoBounds = (host: Element, pseudo: '::before' | '::after') => {
      const hostRect = host.getBoundingClientRect();
      const cs = getComputedStyle(host, pseudo);
      if (cs.display === 'none' || cs.visibility === 'hidden' || cs.content === 'none') return undefined;

      const px = (value: string): number | undefined => {
        if (!value || value === 'auto') return undefined;
        const parsed = parseFloat(value);
        return Number.isFinite(parsed) ? parsed : undefined;
      };

      const left = px(cs.left);
      const right = px(cs.right);
      const top = px(cs.top);
      const bottom = px(cs.bottom);
      let width = px(cs.width);
      let height = px(cs.height);

      if (width === undefined && left !== undefined && right !== undefined) {
        width = Math.max(0, hostRect.width - left - right);
      }
      if (height === undefined && top !== undefined && bottom !== undefined) {
        height = Math.max(0, hostRect.height - top - bottom);
      }
      width ??= hostRect.width;
      height ??= hostRect.height;

      const x = left !== undefined
        ? hostRect.left + left
        : right !== undefined
          ? hostRect.right - right - width
          : hostRect.left;
      const y = top !== undefined
        ? hostRect.top + top
        : bottom !== undefined
          ? hostRect.bottom - bottom - height
          : hostRect.top;

      return relBounds(new DOMRect(x, y, width, height));
    };

    const collectCards = (el: Element) => {
      const cardSelectors = [
        ':scope > .tile',
        ':scope > .score-tile',
        ':scope > .gap-row',
        ':scope > .process-step',
        ':scope > .roadmap-phase',
        ':scope > .stat-col',
        ':scope > .benefit-col',
        ':scope > .next-col',
        ':scope > .guard-card',
        ':scope > .panel',
        ':scope > .calc-group',
        ':scope > .cres',
        ':scope > .pillar-item',
        ':scope > .ba-col',
        ':scope > .outcome',
      ];
      const seen = new Set<Element>();
      const cards: Array<{
        selector: string;
        bounds: { x: number; y: number; w: number; h: number };
        classes: string[];
      }> = [];
      for (const selector of cardSelectors) {
        el.querySelectorAll(selector).forEach((child) => {
          if (seen.has(child)) return;
          seen.add(child);
          const rect = child.getBoundingClientRect();
          if (rect.width < 2 || rect.height < 2) return;
          cards.push({
            selector: selector.replace(':scope > ', ''),
            bounds: relBounds(rect),
            classes: classesFor(child),
          });
        });
      }
      return cards;
    };

    const collectTimeline = (el: Element) => {
      const nodes = Array.from(el.querySelectorAll('.tl-node')).map((node) => {
        const rect = node.getBoundingClientRect();
        const classes = classesFor(node);
        return {
          index: node.textContent?.trim() ?? '',
          leftPct: parseFloat(getComputedStyle(node).left) || 0,
          pillarClass: classes.find((c) => c.startsWith('pillar-')),
          bounds: relBounds(rect),
        };
      });
      const axis = el.querySelector('.timeline-axis');
      const axisBounds = axis
        ? (pseudoBounds(axis, '::before') ?? relBounds(axis.getBoundingClientRect()))
        : undefined;
      return { nodes, axisBounds };
    };

    const collectCalcBars = (el: Element) => {
      return Array.from(el.querySelectorAll('.cbar')).map((bar) => {
        const track = bar.querySelector('.cbar-track');
        const trackRect = track?.getBoundingClientRect();
        const segments = track && trackRect
          ? Array.from(track.querySelectorAll('.cbar-fill')).map((seg) => {
            const rect = seg.getBoundingClientRect();
            const classes = classesFor(seg);
            return {
              kind: classes.find((c) => c !== 'cbar-fill') ?? '',
              widthPct: trackRect.width > 0 ? (rect.width / trackRect.width) * 100 : 0,
              color: getComputedStyle(seg).backgroundColor,
            };
          }).filter((seg) => seg.widthPct > 0)
          : [];
        return {
          label: bar.querySelector('.cbar-label')?.textContent?.trim() ?? '',
          segments,
          bounds: trackRect ? relBounds(trackRect) : { x: 0, y: 0, w: 0, h: 0 },
        };
      }).filter((bar) => bar.bounds.w > 0 && bar.bounds.h > 0);
    };

    const collectTable = (table: Element) => {
      const rows = Array.from(table.querySelectorAll('tr'));
      const cells: Array<{
        row: number;
        col: number;
        text: string;
        isHeader: boolean;
        highlighted: boolean;
        fontSize: number;
        color: string;
        weight: string;
        align: string;
        transform: string;
        letterSpacing: number;
        fontFamily: string;
        padTop: number;
        padLeft: number;
        padRight: number;
        lineHeight: number;
        pill?: {
          bounds: { x: number; y: number; w: number; h: number };
          color: string;
          fontSize: number;
          letterSpacing: number;
          fontFamily: string;
          weight: string;
          hasBackground: boolean;
        };
      }> = [];
      const colWidths: number[] = [];
      const rowHeights: number[] = [];
      rows.forEach((row, rowIdx) => {
        let colIdx = 0;
        const rowRect = row.getBoundingClientRect();
        rowHeights[rowIdx] = rowRect.height;
        row.querySelectorAll('th,td').forEach((cell) => {
          const rect = cell.getBoundingClientRect();
          const cs = getComputedStyle(cell);
          colWidths[colIdx] = Math.max(colWidths[colIdx] ?? 0, rect.width);
          // A `.tag` pill carries its own background (native roundRect) and a
          // centered label whose colour differs from the cell. A `.phase-tag`
          // is the label-only variant: blue mono text with NO background, so it
          // must NOT get a roundRect (the standalone `.phase-tag` spec is skipped
          // below) — only its label is drawn. Capture either span's label text
          // box (via a Range over its glyphs, so the text box matches the U4
          // top-anchored model) + style so the label can be drawn over its own
          // box instead of top-left in the a:tbl cell.
          const tag = cell.querySelector(':scope > .tag, :scope > .phase-tag') as HTMLElement | null;
          let tagRect: DOMRect | undefined;
          if (tag) {
            const range = document.createRange();
            range.selectNodeContents(tag);
            const rangeRect = range.getBoundingClientRect();
            tagRect = rangeRect.width > 0 && rangeRect.height > 0
              ? rangeRect
              : tag.getBoundingClientRect();
          }
          const tagCs = tag ? getComputedStyle(tag) : undefined;
          // A label-only pill (`.phase-tag`) has no background box of its own, so
          // the table mapper draws just the label and emits no roundRect for it.
          const tagHasBackground = !!tag && !tag.classList.contains('phase-tag');
          cells.push({
            row: rowIdx,
            col: colIdx,
            text: cell.textContent?.replace(/\s+/g, ' ').trim() ?? '',
            isHeader: cell.closest('thead') !== null,
            highlighted: cell.classList.contains('mat-hit'),
            fontSize: parseFloat(cs.fontSize),
            color: cs.color,
            weight: cs.fontWeight,
            align: cs.textAlign,
            transform: cs.textTransform,
            letterSpacing: parseFloat(cs.letterSpacing) || 0,
            fontFamily: cs.fontFamily,
            padTop: parseFloat(cs.paddingTop) || 0,
            padLeft: parseFloat(cs.paddingLeft) || 0,
            padRight: parseFloat(cs.paddingRight) || 0,
            lineHeight: parseFloat(cs.lineHeight) || parseFloat(cs.fontSize) * 1.2,
            ...(tag && tagRect && tagCs
              ? {
                pill: {
                  bounds: relBounds(tagRect),
                  color: tagCs.color,
                  fontSize: parseFloat(tagCs.fontSize),
                  letterSpacing: parseFloat(tagCs.letterSpacing) || 0,
                  fontFamily: tagCs.fontFamily,
                  weight: tagCs.fontWeight,
                  hasBackground: tagHasBackground,
                },
              }
              : {}),
          });
          colIdx += (cell as HTMLTableCellElement).colSpan || 1;
        });
      });
      const cols = cells.reduce((max, cell) => Math.max(max, cell.col + 1), 0);
      return { rows: rows.length, cols, cells, colWidths, rowHeights };
    };

    // Capture a simple filled-box descriptor (background, corner radius, shadow)
    // so single-rect components like `.takeaway` can be drawn as a native
    // roundRect instead of a resampled raster. Text inside stays native (it is
    // measured + painted separately on top), so only the chrome is described.
    const collectBox = (el: Element): {
      fill: string;
      radius: number;
      boxShadow: string;
    } => {
      const cs = getComputedStyle(el);
      const radius = Math.max(
        parseFloat(cs.borderTopLeftRadius) || 0,
        parseFloat(cs.borderTopRightRadius) || 0,
        parseFloat(cs.borderBottomLeftRadius) || 0,
        parseFloat(cs.borderBottomRightRadius) || 0,
      );
      return { fill: cs.backgroundColor, radius, boxShadow: cs.boxShadow };
    };

    const collectMeta = (el: Element): Record<string, unknown> | undefined => {
      const meta: Record<string, unknown> = {};
      if (el.tagName === 'TABLE') {
        Object.assign(meta, collectTable(el));
      }
      if (el.matches('.takeaway')) {
        meta.box = collectBox(el);
      }
      if (
        el.matches('.quad,.guard-grid,.score-row,.gap-map,.process-flow,.roadmap-grid,.stat-cols,.benefit-cols,.next-cols,.calc')
      ) {
        meta.cards = collectCards(el);
      }
      if (el.matches('.timeline')) {
        Object.assign(meta, collectTimeline(el));
      }
      if (el.matches('.calc')) {
        meta.bars = collectCalcBars(el);
      }
      return Object.keys(meta).length > 0 ? meta : undefined;
    };

    const specs: Array<{
      id: string;
      rootSelector: string;
      sourceSelector: string;
      bounds: { x: number; y: number; w: number; h: number };
      classes: string[];
      tagName: string;
      dataName?: string;
      meta?: Record<string, unknown>;
    }> = [];
    const seenNodes = new Set<Element>();

    for (const sel of sels) {
      const nodes = slide.querySelectorAll(sel);
      nodes.forEach((el, idx) => {
        if (seenNodes.has(el)) return;
        seenNodes.add(el);
        // A `.phase-tag` inside a data table is a label-only pill with NO
        // background. Its blue mono label is drawn by the table mapper (via the
        // captured cell `pill`), so emitting a standalone spec here would only
        // add a spurious pale roundRect the browser never paints. Skip it.
        // (`.tag` pills DO carry a real background and are kept.)
        if (el.classList.contains('phase-tag') && el.closest('table.data-table')) return;
        const rect = el.getBoundingClientRect();
        if (rect.width < 2 || rect.height < 2) return;
        const id = `html2pptx-component-${specs.length}`;
        el.setAttribute('data-html2pptx-component-id', id);
        const sourceSelector = `[data-html2pptx-component-id="${id}"]`;
        specs.push({
          id: `${sel}-${idx}`,
          rootSelector: sourceSelector,
          sourceSelector,
          bounds: relBounds(rect),
          classes: Array.from(el.classList),
          tagName: el.tagName,
          dataName,
          meta: collectMeta(el),
        });
      });
    }
    return specs;
  }, selectors);
}

/** A solid-colour legend marker box recovered for native emission. */
export interface SwatchBox {
  bounds: { x: number; y: number; w: number; h: number };
  /** Computed background colour (rgb/rgba string). */
  color: string;
  radius: number;
}

/**
 * Recover legend swatch boxes (`.swatch` colour markers) on the current slide.
 *
 * A `.radar-legend` (and similar legends) is measured as a single text block, so
 * `applyTextExclusion` sets `visibility:hidden` on the whole legend before raster
 * capture. Its child `.swatch` spans carry no text of their own — they are pure
 * solid-colour boxes — but they inherit the legend's hidden visibility, so the
 * generic decompose pass (which skips `visibility:hidden` elements) drops them and
 * the coloured squares vanish from the output, leaving the legend labels running
 * together. `getBoundingClientRect` still returns valid layout for hidden elements,
 * so we capture each swatch's box + own background colour here and emit it as a
 * native solid rect in assemble, independent of the legend's text-exclusion state.
 */
export async function discoverLegendSwatches(page: Page): Promise<SwatchBox[]> {
  return page.evaluate(() => {
    const slide = document.querySelector('.slide.current');
    const stage = document.getElementById('stage');
    if (!slide || !stage) return [] as Array<{
      bounds: { x: number; y: number; w: number; h: number };
      color: string;
      radius: number;
    }>;

    const stageRect = stage.getBoundingClientRect();
    const parseAlpha = (color: string): number => {
      const m = color.match(/rgba?\(([^)]+)\)/);
      if (!m) return 1;
      const parts = m[1].split(',').map((v) => v.trim());
      return parts.length >= 4 ? parseFloat(parts[3]) : 1;
    };

    const boxes: Array<{
      bounds: { x: number; y: number; w: number; h: number };
      color: string;
      radius: number;
    }> = [];

    slide.querySelectorAll('.swatch').forEach((el) => {
      const cs = getComputedStyle(el);
      // Skip a swatch the author themselves hid (display:none); an inherited
      // visibility:hidden from text exclusion is expected and is exactly why the
      // box must be recovered here.
      if (cs.display === 'none') return;
      const bg = cs.backgroundColor;
      if (!bg || bg === 'transparent' || bg === 'rgba(0, 0, 0, 0)' || parseAlpha(bg) < 0.05) return;
      const rect = el.getBoundingClientRect();
      if (rect.width < 1 || rect.height < 1) return;
      const radius = Math.max(
        parseFloat(cs.borderTopLeftRadius) || 0,
        parseFloat(cs.borderTopRightRadius) || 0,
        parseFloat(cs.borderBottomLeftRadius) || 0,
        parseFloat(cs.borderBottomRightRadius) || 0,
      );
      boxes.push({
        bounds: {
          x: rect.left - stageRect.left,
          y: rect.top - stageRect.top,
          w: rect.width,
          h: rect.height,
        },
        color: bg,
        radius,
      });
    });

    return boxes;
  });
}

/** Selectors for component roots that matched the registry (used to skip generic decompose). */
export function selectorsForSpecs(specs: ComponentSpec[]): string[] {
  const selectors = new Set<string>();
  for (const spec of specs) {
    if (matchComponent(spec)) {
      selectors.add(spec.rootSelector);
    }
  }
  return [...selectors];
}

/**
 * Order component specs so a container paints beneath the components it encloses.
 *
 * Components are appended to the spTree in array order (earlier = lower z). When a
 * container component (e.g. a `.quad` grid that draws opaque `.tile` card fills)
 * is discovered *after* a component nested inside it (e.g. a `.tile-ic` icon, which
 * is rasterized as its own picture), the container's fill paints over the inner
 * component and hides it. That is the icon-on-card occlusion: the registry visits
 * `.tile-ic` before `.quad`, so the gray card fill lands on top of the icon.
 *
 * Sorting by descending bounds area is a total order consistent with geometric
 * containment — a container is always strictly larger than what it contains — so
 * an enclosing component sorts first (lower z) and the components nested inside it
 * paint on top. The sort is stabilized on the original discovery index, so equal-
 * area components keep their order and components that don't nest one inside the
 * other are unaffected (their relative z-order is irrelevant when they don't
 * overlap, and preserved when they tie on area).
 */
export function orderComponentsForPaint(specs: ComponentSpec[]): ComponentSpec[] {
  const indexed = specs.map((spec, index) => ({ spec, index }));
  indexed.sort((a, b) => {
    const areaA = a.spec.bounds.w * a.spec.bounds.h;
    const areaB = b.spec.bounds.w * b.spec.bounds.h;
    if (areaA !== areaB) return areaB - areaA;
    return a.index - b.index;
  });
  return indexed.map((entry) => entry.spec);
}
