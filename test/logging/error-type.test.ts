import { describe, expect, it } from 'vitest';
import { DeckContractError } from '../../src/validate/deck-contract.js';
import {
  classifyError,
  classifyPptxValidationError,
  ERROR_TYPE,
} from '../../src/logging/logger.js';

describe('classifyError', () => {
  it('classifies deck contract asset failures', () => {
    expect(
      classifyError(new DeckContractError('Deck contract violation: broken asset reference "logo.png"')),
    ).toBe(ERROR_TYPE.CONTRACT_ASSET);
  });

  it('classifies deck contract structure failures', () => {
    expect(
      classifyError(new DeckContractError('Deck contract violation: missing #stage element')),
    ).toBe(ERROR_TYPE.CONTRACT_DECK);
  });

  it('classifies missing input HTML', () => {
    expect(classifyError(new DeckContractError('Input HTML not found: /tmp/missing.html'))).toBe(
      ERROR_TYPE.CONTRACT_INPUT,
    );
  });

  it('classifies Playwright timeouts', () => {
    const err = new Error('page.waitForSelector: Timeout 15000ms exceeded');
    err.name = 'TimeoutError';
    expect(classifyError(err)).toBe(ERROR_TYPE.BROWSER_TIMEOUT);
  });

  it('classifies LibreOffice subprocess failures', () => {
    expect(classifyError(new Error('LibreOffice (soffice) not found'))).toBe(
      ERROR_TYPE.SUBPROCESS_LIBREOFFICE,
    );
  });

  it('classifies Ghostscript subprocess failures', () => {
    expect(classifyError(new Error('Ghostscript (gs) not found'))).toBe(
      ERROR_TYPE.SUBPROCESS_GHOSTSCRIPT,
    );
  });

  it('classifies browser launch failures', () => {
    expect(classifyError(new Error('Browser launch failed: Executable does not exist'))).toBe(
      ERROR_TYPE.BROWSER_LAUNCH,
    );
  });
});

describe('classifyPptxValidationError', () => {
  it('classifies XSD validation failures', () => {
    expect(
      classifyPptxValidationError('OOXML schema validation failed: invalid element (ppt/slides/slide1.xml)'),
    ).toBe(ERROR_TYPE.OOXML_SCHEMA);
  });

  it('classifies structural validation failures', () => {
    expect(classifyPptxValidationError('zip integrity check failed: bad archive')).toBe(
      ERROR_TYPE.OOXML_STRUCTURE,
    );
  });
});
