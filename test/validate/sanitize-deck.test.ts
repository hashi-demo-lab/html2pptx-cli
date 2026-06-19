import { describe, expect, it } from 'vitest';
import { isAllowedDeckScript, sanitizeDeckHtml } from '../../src/validate/deck-contract.js';

describe('sanitizeDeckHtml', () => {
  it('preserves the calculator range inputs and output readouts', () => {
    // The sample deck's "Business Value" calculator script bails on
    // `if (!getElementById('in-queue')) return;`, so dropping these form
    // controls leaves every .cbar bar at width 0 and every .cres result at " - ".
    const html = `<section><label for="in-queue">Backlog wait <output id="out-queue">2 weeks</output></label><input type="range" id="in-queue" min="0" max="26" step="1" value="2"></section>`;
    const sanitized = sanitizeDeckHtml(html);
    expect(sanitized).toContain('id="in-queue"');
    expect(sanitized).toContain('type="range"');
    expect(sanitized).toContain('<output');
    expect(sanitized).toContain('id="out-queue"');
  });
});

describe('isAllowedDeckScript', () => {
  it('allows sample deck calculator inline script', () => {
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
