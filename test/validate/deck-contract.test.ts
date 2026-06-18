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

  it('rejects url() in linked stylesheet pointing outside inputDir', async () => {
    const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'deck-contract-'));
    tmpDirs.push(dir);
    await fs.mkdir(path.join(dir, 'styles'));
    await fs.writeFile(
      path.join(dir, 'styles', 'main.css'),
      `.hero { background-image: url('../../outside.png'); }`,
    );
    const file = path.join(dir, 'linked-css-escape.html');
    await fs.writeFile(
      file,
      `<html><head><link rel="stylesheet" href="styles/main.css"></head>
       <body><div id="stage" style="width:1280px;height:720px"><section class="slide"></section></div></body></html>`,
    );
    await expect(validateDeckContract(file)).rejects.toThrow(/escapes deck directory/);
  });

  it('rejects broken url() in linked stylesheet', async () => {
    const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'deck-contract-'));
    tmpDirs.push(dir);
    await fs.mkdir(path.join(dir, 'styles'));
    await fs.writeFile(
      path.join(dir, 'styles', 'main.css'),
      `.hero { background-image: url('./missing.png'); }`,
    );
    const file = path.join(dir, 'linked-css-broken.html');
    await fs.writeFile(
      file,
      `<html><head><link rel="stylesheet" href="styles/main.css"></head>
       <body><div id="stage" style="width:1280px;height:720px"><section class="slide"></section></div></body></html>`,
    );
    await expect(validateDeckContract(file)).rejects.toThrow(/broken asset reference/);
  });

  it('accepts relative url() in linked stylesheet', async () => {
    const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'deck-contract-'));
    tmpDirs.push(dir);
    await fs.mkdir(path.join(dir, 'styles'));
    await fs.writeFile(path.join(dir, 'styles', 'logo.png'), 'png-data');
    await fs.writeFile(
      path.join(dir, 'styles', 'main.css'),
      `.hero { background-image: url('./logo.png'); }`,
    );
    const file = path.join(dir, 'linked-css-valid.html');
    await fs.writeFile(
      file,
      `<html><head><link rel="stylesheet" href="styles/main.css"></head>
       <body><div id="stage" style="width:1280px;height:720px"><section class="slide"></section></div></body></html>`,
    );
    const result = await validateDeckContract(file);
    expect(result.slideCount).toBe(1);
  });

  it('rejects @import in linked stylesheet pointing outside inputDir', async () => {
    const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'deck-contract-'));
    tmpDirs.push(dir);
    await fs.mkdir(path.join(dir, 'styles'));
    await fs.writeFile(path.join(dir, 'styles', 'main.css'), `@import url('../../outside.css');`);
    const file = path.join(dir, 'linked-css-import-escape.html');
    await fs.writeFile(
      file,
      `<html><head><link rel="stylesheet" href="styles/main.css"></head>
       <body><div id="stage" style="width:1280px;height:720px"><section class="slide"></section></div></body></html>`,
    );
    await expect(validateDeckContract(file)).rejects.toThrow(/escapes deck directory/);
  });

  it('validates assets referenced via @import chain in linked stylesheets', async () => {
    const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'deck-contract-'));
    tmpDirs.push(dir);
    await fs.mkdir(path.join(dir, 'styles'));
    await fs.writeFile(path.join(dir, 'styles', 'logo.png'), 'png-data');
    await fs.writeFile(path.join(dir, 'styles', 'fonts.css'), `@import './theme.css';`);
    await fs.writeFile(
      path.join(dir, 'styles', 'theme.css'),
      `.brand { background-image: url('./logo.png'); }`,
    );
    await fs.writeFile(path.join(dir, 'styles', 'main.css'), `@import './fonts.css';`);
    const file = path.join(dir, 'linked-css-import-chain.html');
    await fs.writeFile(
      file,
      `<html><head><link rel="stylesheet" href="styles/main.css"></head>
       <body><div id="stage" style="width:1280px;height:720px"><section class="slide"></section></div></body></html>`,
    );
    const result = await validateDeckContract(file);
    expect(result.slideCount).toBe(1);
  });

  it('rejects remote img src URLs', async () => {
    const file = await writeFixture(
      'remote-img.html',
      `<html><body><div id="stage" style="width:1280px;height:720px">
        <section class="slide"></section>
        <img src="https://example.com/logo.png" />
      </div></body></html>`,
    );
    await expect(validateDeckContract(file)).rejects.toThrow(/remote asset reference/);
  });

  it('rejects inline event handler attributes', async () => {
    const file = await writeFixture(
      'onclick.html',
      `<html><body><div id="stage" style="width:1280px;height:720px">
        <section class="slide" onclick="alert(1)"></section>
      </div></body></html>`,
    );
    await expect(validateDeckContract(file)).rejects.toThrow(/inline event handler/);
  });

  it('strips disallowed scripts and writes sanitized html path', async () => {
    const file = await writeFixture(
      'evil-script.html',
      `<html><body><div id="stage" style="width:1280px;height:720px">
        <section class="slide"></section>
        <script>fetch('https://evil.example/x')</script>
      </div></body></html>`,
    );
    const result = await validateDeckContract(file);
    expect(result.sanitizedHtmlPath).toBeTruthy();
    const sanitized = await fs.readFile(result.sanitizedHtmlPath!, 'utf8');
    expect(sanitized).not.toContain('evil.example');
    expect(sanitized).not.toMatch(/<script/i);
  });

  it('preserves allowlisted calculator and navigation scripts in sanitized html', async () => {
    const file = await writeFixture(
      'allowed-scripts.html',
      `<html><body><div id="stage" style="width:1280px;height:720px"><section class="slide"></section></div>
      <script>(function(){var slides=document.querySelectorAll('.slide');function go(n){slides.forEach(function(sl,i){sl.classList.toggle('current',i===n);});location.hash='#/'+(n+1);} go(0);})();</script>
      <script>(function(){if(!document.getElementById('in-queue'))return;function render(){document.getElementById('out-queue').textContent='2 weeks';} render();})();</script>
      </body></html>`,
    );
    const result = await validateDeckContract(file);
    const sanitized = await fs.readFile(result.sanitizedHtmlPath!, 'utf8');
    expect(sanitized.match(/<script/gi)?.length).toBe(2);
    expect(sanitized).toContain("document.getElementById('in-queue')");
    expect(sanitized).toContain('location.hash');
  });

  it('preserves deck navigation buttons required by inline slide scripts', async () => {
    const file = await writeFixture(
      'nav-buttons.html',
      `<html><body><div id="stage" style="width:1280px;height:720px"><section class="slide"></section></div>
      <button id="prev" aria-label="Previous slide">←</button>
      <button id="next" aria-label="Next slide">→</button>
      <script>(function(){document.getElementById('next').addEventListener('click',function(){});document.getElementById('prev').addEventListener('click',function(){});var slides=document.querySelectorAll('.slide');function go(n){slides.forEach(function(sl,i){sl.classList.toggle('current',i===n);});} go(0);})();</script>
      </body></html>`,
    );
    const result = await validateDeckContract(file);
    const sanitized = await fs.readFile(result.sanitizedHtmlPath!, 'utf8');
    expect(sanitized).toContain('id="next"');
    expect(sanitized).toContain('id="prev"');
  });
});
