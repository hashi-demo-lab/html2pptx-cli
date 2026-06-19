import type { Page } from 'playwright';

/** Class applied to DOM spans injected to replace CSS ::before text (KTD7) */
export const INJECTED_CONTENT_CLASS = 'html2pptx-injected';
export const SUPPRESS_BEFORE_CLASS = 'html2pptx-suppress-before';

/** Known sample-deck hero-pillar ::before label */
export const HERO_PILLARS_LABEL = 'Assessed across';

/**
 * Inject real DOM nodes for CSS `content:` text that measurement cannot see.
 * Currently handles `.hero-pillars::before` on the title slide.
 */
export async function injectKnownContent(page: Page): Promise<number> {
  return page.evaluate(
    ({ injectedClass, label, suppressBeforeClass }) => {
      const root = document.querySelector('.slide.current') ?? document.querySelector('.slide');
      if (!root) return 0;

      let count = 0;
      root.querySelectorAll('.hero-pillars').forEach((el) => {
        if (el.querySelector(`.${injectedClass}[data-html2pptx-injected="hero-pillars"]`)) {
          return;
        }

        const before = getComputedStyle(el, '::before');
        const raw = before.content;
        if (!raw || raw === 'none' || raw === 'normal') return;

        const text = raw.replace(/^["'](.*)["']$/, '$1').trim();
        if (!text) return;

        const span = document.createElement('span');
        span.className = injectedClass;
        span.textContent = text || label;
        span.setAttribute('data-html2pptx-injected', 'hero-pillars');
        span.style.font = before.font;
        span.style.fontSize = before.fontSize;
        span.style.fontWeight = before.fontWeight;
        span.style.fontFamily = before.fontFamily;
        span.style.letterSpacing = before.letterSpacing;
        span.style.textTransform = before.textTransform;
        span.style.color = before.color;
        span.style.whiteSpace = 'nowrap';

        el.classList.add(suppressBeforeClass);
        el.insertBefore(span, el.firstChild);
        count += 1;
      });

      return count;
    },
    {
      injectedClass: INJECTED_CONTENT_CLASS,
      label: HERO_PILLARS_LABEL,
      suppressBeforeClass: SUPPRESS_BEFORE_CLASS,
    },
  );
}
