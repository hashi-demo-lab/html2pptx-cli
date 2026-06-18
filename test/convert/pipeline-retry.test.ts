import { describe, expect, it, vi } from 'vitest';
import { P, type PmlPackage, type PmlPart } from 'openxmlsdkts';
import { isTransientSlideError } from '../../src/cli/errors.js';
import {
  SLIDE_MAX_RETRIES,
  SLIDE_RETRY_BACKOFF_MS,
  withSlideRetry,
} from '../../src/convert/pipeline.js';
import { RelationshipAllocator } from '../../src/pptx/relationships.js';
import { addSlide, getFirstSlide, getSpTree, resetSpTree } from '../../src/pptx/slide.js';
import { SpTreeBuilder, boundsFromPx } from '../../src/pptx/sp-tree.js';
import { buildSolidRoundRect } from '../../src/pptx/shapes.js';
import { openTemplate } from '../../src/pptx/template.js';

/** Total attempts inside cockatiel slideRetryPolicy before recycle (maxAttempts + 1). */
const SLIDE_POLICY_ATTEMPTS = SLIDE_MAX_RETRIES + 1;

describe('isTransientSlideError', () => {
  it('detects Playwright TimeoutError', () => {
    const err = new Error('page.waitForSelector: Timeout 15000ms exceeded');
    err.name = 'TimeoutError';
    expect(isTransientSlideError(err)).toBe(true);
  });

  it('detects navigation failures', () => {
    expect(isTransientSlideError(new Error('Navigation failed: net::ERR_FAILED'))).toBe(true);
    expect(isTransientSlideError(new Error('Navigation timeout of 15000 ms exceeded'))).toBe(true);
  });

  it('detects closed target errors', () => {
    expect(isTransientSlideError(new Error('Target page, context or browser has been closed'))).toBe(true);
  });

  it('rejects conversion logic errors immediately', () => {
    expect(isTransientSlideError(new Error('Invalid layer bounds'))).toBe(false);
    expect(isTransientSlideError(new Error('Deck contract violation: missing #stage element'))).toBe(false);
  });
});

describe('withSlideRetry', () => {
  it('succeeds on first attempt without retrying', async () => {
    const fn = vi.fn().mockResolvedValue(undefined);
    await withSlideRetry(fn);
    expect(fn).toHaveBeenCalledTimes(1);
  });

  it('retries transient failures with backoff then succeeds', async () => {
    vi.useFakeTimers();
    try {
      const fn = vi
        .fn()
        .mockRejectedValueOnce(Object.assign(new Error('Timeout 15000ms exceeded'), { name: 'TimeoutError' }))
        .mockRejectedValueOnce(new Error('Navigation failed: net::ERR_FAILED'))
        .mockResolvedValue(undefined);
      const onRetry = vi.fn();

      const promise = withSlideRetry(fn, { onRetry });
      await vi.runAllTimersAsync();
      await promise;

      expect(fn).toHaveBeenCalledTimes(3);
      expect(onRetry).toHaveBeenCalledTimes(2);
      expect(onRetry.mock.calls[0][0].delayMs).toBe(SLIDE_RETRY_BACKOFF_MS[0]);
      expect(onRetry.mock.calls[1][0].delayMs).toBe(SLIDE_RETRY_BACKOFF_MS[1]);
    } finally {
      vi.useRealTimers();
    }
  });

  it('fails immediately on non-transient errors', async () => {
    const fn = vi.fn().mockRejectedValue(new Error('Invalid layer bounds'));
    await expect(withSlideRetry(fn)).rejects.toThrow('Invalid layer bounds');
    expect(fn).toHaveBeenCalledTimes(1);
  });

  it('recycles browser after repeated transient failure then succeeds', async () => {
    vi.useFakeTimers();
    try {
      const transient = Object.assign(new Error('Timeout 15000ms exceeded'), { name: 'TimeoutError' });
      const fn = vi.fn();
      for (let i = 0; i < SLIDE_POLICY_ATTEMPTS; i++) {
        fn.mockRejectedValueOnce(transient);
      }
      fn.mockResolvedValue(undefined);
      const recycleBrowser = vi.fn().mockResolvedValue(undefined);

      const promise = withSlideRetry(fn, { recycleBrowser });
      await vi.runAllTimersAsync();
      await promise;

      expect(fn).toHaveBeenCalledTimes(SLIDE_POLICY_ATTEMPTS + 1);
      expect(recycleBrowser).toHaveBeenCalledTimes(1);
    } finally {
      vi.useRealTimers();
    }
  });

  it('throws after exhausting retries and post-recycle attempt', async () => {
    vi.useFakeTimers();
    try {
      const transient = Object.assign(new Error('Timeout 15000ms exceeded'), { name: 'TimeoutError' });
      const fn = vi.fn().mockRejectedValue(transient);
      const recycleBrowser = vi.fn().mockResolvedValue(undefined);

      const promise = withSlideRetry(fn, { recycleBrowser });
      const assertion = expect(promise).rejects.toThrow('Timeout 15000ms exceeded');
      await vi.runAllTimersAsync();
      await assertion;

      expect(fn).toHaveBeenCalledTimes(SLIDE_POLICY_ATTEMPTS + 1);
      expect(recycleBrowser).toHaveBeenCalledTimes(1);
    } finally {
      vi.useRealTimers();
    }
  });
});

describe('per-slide conversion idempotency under retry', () => {
  /** Count direct p:sp children of a slide's spTree (appended shapes). */
  async function countSpChildren(slidePart: PmlPart): Promise<number> {
    const spTree = await getSpTree(slidePart);
    return Array.from(spTree.elements(P.sp)).length;
  }

  // Mirror pipeline.ts: allocate each slide's part once (memoized) and reset its
  // spTree at the start of every attempt so retries reuse the same part.
  function makeSlideDriver(pkg: PmlPackage, presentation: PmlPart, relAlloc: RelationshipAllocator) {
    const cache = new Map<number, PmlPart>();
    const getOrAllocate = async (slideNumber: number): Promise<PmlPart> => {
      const cached = cache.get(slideNumber);
      if (cached) return cached;
      const part = slideNumber === 1
        ? await getFirstSlide(presentation)
        : await addSlide(pkg, presentation, relAlloc);
      cache.set(slideNumber, part);
      return part;
    };
    return { getOrAllocate };
  }

  it('reuses the slide part on retry so the deck keeps exactly slideCount slides', async () => {
    const pkg = await openTemplate();
    const presentation = (await pkg.presentationPart())!;
    const relAlloc = await RelationshipAllocator.fromPackage(pkg);
    const { getOrAllocate } = makeSlideDriver(pkg, presentation, relAlloc);

    // Slide 1 converts cleanly.
    {
      const part = await getOrAllocate(1);
      await resetSpTree(part);
      const builder = await SpTreeBuilder.create(pkg, part, relAlloc);
      const id = builder.getIdAllocator().allocate();
      builder.appendShape(buildSolidRoundRect(id, boundsFromPx(0, 0, 100, 100), { r: 1, g: 2, b: 3 }));
      await builder.finalize();
    }

    // Slide 2: first attempt throws after a partial spTree mutation, second succeeds.
    let attempt = 0;
    const convertSlide2 = async (): Promise<void> => {
      attempt += 1;
      const part = await getOrAllocate(2);
      // Each attempt resets to a blank scaffold (pipeline behavior) so retried
      // appends don't accumulate.
      await resetSpTree(part);
      const builder = await SpTreeBuilder.create(pkg, part, relAlloc);
      const id = builder.getIdAllocator().allocate();
      builder.appendShape(buildSolidRoundRect(id, boundsFromPx(0, 0, 50, 50), { r: 4, g: 5, b: 6 }));
      await builder.finalize();
      if (attempt === 1) {
        throw Object.assign(new Error('Timeout 15000ms exceeded'), { name: 'TimeoutError' });
      }
    };

    vi.useFakeTimers();
    try {
      const promise = withSlideRetry(convertSlide2);
      await vi.runAllTimersAsync();
      await promise;
    } finally {
      vi.useRealTimers();
    }

    expect(attempt).toBe(2);

    // No duplicate/orphan slide: addSlide ran exactly once for slide 2.
    const slides = await presentation.slideParts();
    expect(slides).toHaveLength(2);

    // p:sldIdLst has exactly two entries (no double-appended sldId).
    const presDoc = await presentation.getXDocument();
    const sldIds = Array.from(presDoc.root!.element(P.sldIdLst)!.elements(P.sldId));
    expect(sldIds).toHaveLength(2);

    // Slide 2 spTree was reset between attempts: exactly one appended shape, not two.
    expect(await countSpChildren(slides[1])).toBe(1);
  });
});
