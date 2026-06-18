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
});
