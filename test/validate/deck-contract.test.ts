import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { afterEach, describe, expect, it } from 'vitest';
import { DeckContractError, validateDeckContract } from '../../src/validate/deck-contract.js';

const tmpDirs: string[] = [];

async function writeFixture(name: string, html: string): Promise<string> {
  const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'deck-contract-'));
  tmpDirs.push(dir);
  const file = path.join(dir, name);
  await fs.writeFile(file, html);
  return file;
}

afterEach(async () => {
  for (const dir of tmpDirs.splice(0)) {
    await fs.rm(dir, { recursive: true, force: true });
  }
});

describe('deck contract', () => {
  it('accepts valid deck HTML', async () => {
    const file = await writeFixture(
      'valid.html',
      `<html><body><div id="stage" style="width:1280px;height:720px"><section class="slide"></section></div></body></html>`,
    );
    const result = await validateDeckContract(file);
    expect(result.slideCount).toBe(1);
  });

  it('rejects missing #stage', async () => {
    const file = await writeFixture('no-stage.html', '<html><body></body></html>');
    await expect(validateDeckContract(file)).rejects.toThrow(DeckContractError);
  });

  it('rejects missing slides', async () => {
    const file = await writeFixture(
      'no-slides.html',
      `<html><body><div id="stage" style="width:1280px;height:720px"></div></body></html>`,
    );
    await expect(validateDeckContract(file)).rejects.toThrow(/no .slide sections/);
  });
});
