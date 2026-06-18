import {
  circuitBreaker,
  ConsecutiveBreaker,
  handleWhen,
  IterableBackoff,
  retry,
  timeout,
  TimeoutStrategy,
  wrap,
} from 'cockatiel';
import { isTransientLibreOfficeError, isTransientSlideError } from '../cli/errors.js';

/** Backoff delays (ms) between slide conversion retries. */
export const SLIDE_RETRY_BACKOFF_MS = [500, 1000] as const;

/** Retries after the initial attempt before optionally recycling the browser session. */
export const SLIDE_MAX_RETRIES = 2;

/** Playwright navigation / slide activation budget (matches slide-nav timeouts). */
export const BROWSER_NAVIGATION_TIMEOUT_MS = 15_000;

/** Per-layer LibreOffice render subprocess budget (outer cap; per-layer deadline still applies). */
export const LIBRE_OFFICE_RENDER_TIMEOUT_MS = 120_000;

/** Open LO circuit after this many consecutive transient subprocess failures. */
export const LO_CIRCUIT_BREAKER_THRESHOLD = 5;

/** Wait before half-open probe after LO circuit opens. */
export const LO_CIRCUIT_HALF_OPEN_AFTER_MS = 30_000;

/** LO render retries after the initial attempt. */
export const LO_RENDER_MAX_RETRIES = 1;

const slideRetry = retry(handleWhen(isTransientSlideError), {
  maxAttempts: SLIDE_MAX_RETRIES + 1,
  backoff: new IterableBackoff([...SLIDE_RETRY_BACKOFF_MS]),
});

const browserNavigationTimeout = timeout(BROWSER_NAVIGATION_TIMEOUT_MS, TimeoutStrategy.Cooperative);

const browserNavigationBreaker = circuitBreaker(handleWhen(isTransientSlideError), {
  halfOpenAfter: LO_CIRCUIT_HALF_OPEN_AFTER_MS,
  breaker: new ConsecutiveBreaker(LO_CIRCUIT_BREAKER_THRESHOLD),
});

/** Browser hash navigation: timeout + breaker (retries handled by {@link slideRetryPolicy}). */
export const browserNavigationPolicy = wrap(browserNavigationTimeout, browserNavigationBreaker);

/** Slide conversion / capture retries (transient Playwright failures only). */
export const slideRetryPolicy = slideRetry;

const loRetry = retry(handleWhen(isTransientLibreOfficeError), {
  maxAttempts: LO_RENDER_MAX_RETRIES + 1,
  backoff: new IterableBackoff([500]),
});

/** Shared across per-layer diff renders so a wedged LO stops retry storms. */
export const libreOfficeCircuitBreaker = circuitBreaker(handleWhen(isTransientLibreOfficeError), {
  halfOpenAfter: LO_CIRCUIT_HALF_OPEN_AFTER_MS,
  breaker: new ConsecutiveBreaker(LO_CIRCUIT_BREAKER_THRESHOLD),
});

const loRenderTimeout = timeout(LIBRE_OFFICE_RENDER_TIMEOUT_MS, TimeoutStrategy.Cooperative);

/** Per-layer / throwaway-slide LO→PDF→GS pipeline: retry → breaker → timeout. */
export const libreOfficeRenderPolicy = wrap(loRetry, libreOfficeCircuitBreaker, loRenderTimeout);
