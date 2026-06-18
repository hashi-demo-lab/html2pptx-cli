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

  it('rejects asset refs that escape the deck directory', async () => {
    const file = await writeFixture(
      'escape.html',
      `<html><head><link rel="stylesheet" href="../outside.css"></head>
       <body><div id="stage" style="width:1280px;height:720px"><section class="slide"></section></div></body></html>`,
    );
    await expect(validateDeckContract(file)).rejects.toThrow(/escapes deck directory/);
  });

  it('rejects absolute asset references', async () => {
    const file = await writeFixture(
      'abs-ref.html',
      `<html><body><div id="stage" style="width:1280px;height:720px">
        <section class="slide"></section>
        <script src="/etc/passwd"></script>
      </div></body></html>`,
    );
    await expect(validateDeckContract(file)).rejects.toThrow(/must be relative/);
  });

  it('rejects url() in inline style pointing outside inputDir', async () => {
    const file = await writeFixture(
      'css-url-escape.html',
      `<html><body><div id="stage" style="width:1280px;height:720px;background-image:url('../outside.png')">
        <section class="slide"></section>
      </div></body></html>`,
    );
    await expect(validateDeckContract(file)).rejects.toThrow(/escapes deck directory/);
  });

  it('rejects url() in style block pointing outside inputDir', async () => {
    const file = await writeFixture(
      'css-style-escape.html',
      `<html><head><style>
        @font-face { src: url('../outside.woff2'); }
      </style></head>
      <body><div id="stage" style="width:1280px;height:720px"><section class="slide"></section></div></body></html>`,
    );
    await expect(validateDeckContract(file)).rejects.toThrow(/escapes deck directory/);
  });

  it('accepts relative font url() in style block', async () => {
    const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'deck-contract-'));
    tmpDirs.push(dir);
    await fs.writeFile(path.join(dir, 'font.woff2'), 'font-data');
    const file = path.join(dir, 'font-deck.html');
    await fs.writeFile(
      file,
      `<html><head><style>
        @font-face { font-family: 'Test'; src: url('./font.woff2') format('woff2'); }
      </style></head>
      <body><div id="stage" style="width:1280px;height:720px"><section class="slide"></section></div></body></html>`,
    );
    const result = await validateDeckContract(file);
    expect(result.slideCount).toBe(1);
  });

  it('rejects symlinked assets pointing outside inputDir', async () => {
    const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'deck-contract-'));
    tmpDirs.push(dir);
    const outside = path.join(os.tmpdir(), `outside-${Date.now()}.txt`);
    await fs.writeFile(outside, 'secret');
    const linkTarget = path.join(dir, 'escape.txt');
    await fs.symlink(outside, linkTarget);
    const file = path.join(dir, 'symlink.html');
    await fs.writeFile(
      file,
      `<html><body><div id="stage" style="width:1280px;height:720px">
        <section class="slide"></section>
        <img src="escape.txt" />
      </div></body></html>`,
    );
    await expect(validateDeckContract(file)).rejects.toThrow(/escapes deck directory/);
    await fs.unlink(linkTarget);
    await fs.rm(outside, { force: true });
  });
});
