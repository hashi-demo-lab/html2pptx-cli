import { describe, it, expect } from 'vitest';
import {
  CALCULATOR_DEFAULTS_TIMEOUT_MS,
  FONTS_READY_TIMEOUT_MS,
} from '../src/browser/export-prep.js';

describe('export-prep timeouts', () => {
  it('defines bounded waits for fonts and calculator defaults', () => {
    expect(FONTS_READY_TIMEOUT_MS).toBeGreaterThan(0);
    expect(CALCULATOR_DEFAULTS_TIMEOUT_MS).toBeGreaterThan(0);
  });

  it('FONTS_READY_TIMEOUT_MS is exactly 30_000ms to catch silent regressions', () => {
    expect(FONTS_READY_TIMEOUT_MS).toBe(30_000);
  });

  it('CALCULATOR_DEFAULTS_TIMEOUT_MS is exactly 30_000ms to catch silent regressions', () => {
    expect(CALCULATOR_DEFAULTS_TIMEOUT_MS).toBe(30_000);
  });

  it('timeout constants are finite numbers (not Infinity or NaN)', () => {
    expect(Number.isFinite(FONTS_READY_TIMEOUT_MS)).toBe(true);
    expect(Number.isFinite(CALCULATOR_DEFAULTS_TIMEOUT_MS)).toBe(true);
  });

  // TODO (#15): Behaviour test — verify waitForFontsReady rejects after timeoutMs elapses and
  // resolves when document.fonts.ready resolves. Requires a real or mocked Playwright Page
  // object; add once a lightweight Page stub is available in the test harness.
});
