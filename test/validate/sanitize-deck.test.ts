import { describe, expect, it } from 'vitest';
import { isAllowedDeckScript } from '../../src/validate/deck-contract.js';

describe('isAllowedDeckScript', () => {
  it('allows Pickles calculator inline script', () => {
    const calculator = `(function(){if(!document.getElementById('in-queue'))return;function render(){}})();`;
    expect(isAllowedDeckScript(calculator)).toBe(true);
  });

  it('allows deck hash navigation script', () => {
    const nav = `(function(){var slides=document.querySelectorAll('.slide');location.hash='#/' + 1;slides[0].classList.toggle('current',true);})();`;
    expect(isAllowedDeckScript(nav)).toBe(true);
  });

  it('rejects arbitrary third-party script', () => {
    expect(isAllowedDeckScript(`alert('xss')`)).toBe(false);
  });
});
