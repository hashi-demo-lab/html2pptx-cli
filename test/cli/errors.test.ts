import { describe, it, expect } from 'vitest';
import { BrokenCircuitError } from 'cockatiel';
import {
  isBrowserError,
  isRendererCircuitOpenError,
  isTransientSlideError,
  isTransientLibreOfficeError,
  isPermanentResilienceError,
} from '../../src/cli/errors.js';

describe('isBrowserError', () => {
  it('classifies a Playwright launch error as browser', () => {
    const err = new Error('browserType.launch: Failed to launch chromium');
    expect(isBrowserError(err)).toBe(true);
  });

  it('classifies a "Executable doesn\'t exist" error as browser', () => {
    const err = new Error("Executable doesn't exist at /usr/bin/chromium");
    expect(isBrowserError(err)).toBe(true);
  });

  it('classifies a TimeoutError by name as browser', () => {
    const err = new Error('Timeout 30000ms exceeded');
    err.name = 'TimeoutError';
    expect(isBrowserError(err)).toBe(true);
  });

  it('classifies a playwright navigation error as browser', () => {
    const err = new Error('playwright: target page closed');
    expect(isBrowserError(err)).toBe(true);
  });

  it('does not classify a plain conversion error as browser', () => {
    const err = new Error('Could not pack slides into PPTX');
    expect(isBrowserError(err)).toBe(false);
  });

  it('does not classify an ETIMEDOUT LibreOffice error as browser', () => {
    const err = Object.assign(new Error('LibreOffice failed converting'), { code: 'ETIMEDOUT' });
    expect(isBrowserError(err)).toBe(false);
  });
});

describe('isRendererCircuitOpenError', () => {
  it('classifies a BrokenCircuitError as renderer-unavailable', () => {
    const err = new BrokenCircuitError('Circuit breaker is open');
    expect(isRendererCircuitOpenError(err)).toBe(true);
  });

  it('does not classify a plain Error as renderer-unavailable', () => {
    expect(isRendererCircuitOpenError(new Error('something else'))).toBe(false);
  });

  it('does not classify a string as renderer-unavailable', () => {
    expect(isRendererCircuitOpenError('BrokenCircuitError')).toBe(false);
  });
});

describe('isTransientLibreOfficeError', () => {
  it('classifies ETIMEDOUT as transient', () => {
    const err = Object.assign(new Error('timed out'), { code: 'ETIMEDOUT' });
    expect(isTransientLibreOfficeError(err)).toBe(true);
  });

  it('classifies ESRCH as transient', () => {
    const err = Object.assign(new Error('no such process'), { code: 'ESRCH' });
    expect(isTransientLibreOfficeError(err)).toBe(true);
  });

  it('classifies "LibreOffice failed converting" as transient', () => {
    const err = new Error('LibreOffice failed converting file.pptx');
    expect(isTransientLibreOfficeError(err)).toBe(true);
  });

  it('classifies "Ghostscript failed rendering" as transient', () => {
    const err = new Error('Ghostscript failed rendering slide.pdf');
    expect(isTransientLibreOfficeError(err)).toBe(true);
  });

  it('does not classify a plain conversion error as transient LibreOffice', () => {
    const err = new Error('Could not pack slides into PPTX');
    expect(isTransientLibreOfficeError(err)).toBe(false);
  });
});

describe('isPermanentResilienceError', () => {
  it('classifies a plain error as permanent (should not retry)', () => {
    const err = new Error('some unexpected failure');
    expect(isPermanentResilienceError(err)).toBe(true);
  });

  it('does not classify a transient slide error as permanent', () => {
    const err = new Error('navigation timeout exceeded');
    expect(isPermanentResilienceError(err)).toBe(false);
  });

  it('does not classify a transient LibreOffice error as permanent', () => {
    const err = Object.assign(new Error('LibreOffice failed converting'), { code: 'ETIMEDOUT' });
    expect(isPermanentResilienceError(err)).toBe(false);
  });
});
