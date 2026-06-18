import { describe, expect, it, vi } from 'vitest';
import { isTransientSlideError } from '../../src/cli/errors.js';
import {
  SLIDE_MAX_RETRIES,
  SLIDE_RETRY_BACKOFF_MS,
  withSlideRetry,
} from '../../src/convert/pipeline.js';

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
