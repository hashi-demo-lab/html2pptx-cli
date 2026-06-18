import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { afterEach, describe, expect, it } from 'vitest';
import { runConvertCommand } from '../../src/cli/convert-command.js';
import { EXIT_CODES } from '../../src/cli/exit-codes.js';
import { isBrowserAvailable } from '../support/browser-availability.js';

const tmpDirs: string[] = [];
const browserAvailable = await isBrowserAvailable();

afterEach(async () => {
  for (const dir of tmpDirs.splice(0)) {
    await fs.rm(dir, { recursive: true, force: true });
  }
});

describe('convert command', () => {
  it('rejects HTML with no slides', async () => {
    const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'convert-cli-'));
    tmpDirs.push(dir);
    const html = path.join(dir, 'bad.html');
    await fs.writeFile(
      html,
      `<html><body><div id="stage" style="width:1280px;height:720px"></div></body></html>`,
    );
    const code = await runConvertCommand(html, { output: path.join(dir, 'out.pptx') });
    expect(code).toBe(EXIT_CODES.CONTRACT);
  });

  it.skipIf(!browserAvailable)('converts a minimal valid deck', async () => {
    const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'convert-cli-'));
    tmpDirs.push(dir);
    const html = path.join(dir, 'mini.html');
    await fs.writeFile(
      html,
      `<html><head><style>
        #stage { width:1280px;height:720px;background:#fff;position:relative;font-family:sans-serif }
        .slide { position:absolute;inset:0;padding:48px }
        h1 { font-size:48px;color:#161616 }
      </style></head><body>
        <div id="stage"><section class="slide current"><h1>Hello</h1></section></div>
        <script>
          document.querySelector('.slide').classList.add('current');
        </script>
      </body></html>`,
    );
    const out = path.join(dir, 'out.pptx');
    const code = await runConvertCommand(html, { output: out });
    expect(code).toBe(EXIT_CODES.SUCCESS);
    const stat = await fs.stat(out);
    expect(stat.size).toBeGreaterThan(1000);
  }, 60_000);

  it('returns BROWSER when --check renderer is unavailable', async () => {
    const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'convert-cli-'));
    tmpDirs.push(dir);
    const html = path.join(dir, 'mini.html');
    await fs.writeFile(
      html,
      `<html><head><style>
        #stage { width:1280px;height:720px;background:#fff;position:relative;font-family:sans-serif }
        .slide { position:absolute;inset:0;padding:48px }
        h1 { font-size:48px;color:#161616 }
      </style></head><body>
        <div id="stage"><section class="slide current"><h1>Hello</h1></section></div>
      </body></html>`,
    );
    const prevSoffice = process.env.HTML2PPTX_SOFFICE;
    const prevGs = process.env.HTML2PPTX_GS;
    process.env.HTML2PPTX_SOFFICE = '/nonexistent/soffice';
    process.env.HTML2PPTX_GS = '/nonexistent/gs';
    try {
      const code = await runConvertCommand(html, {
        output: path.join(dir, 'out.pptx'),
        check: true,
      });
      expect(code).toBe(EXIT_CODES.BROWSER);
    } finally {
      if (prevSoffice === undefined) delete process.env.HTML2PPTX_SOFFICE;
      else process.env.HTML2PPTX_SOFFICE = prevSoffice;
      if (prevGs === undefined) delete process.env.HTML2PPTX_GS;
      else process.env.HTML2PPTX_GS = prevGs;
    }
  }, 90_000);
});
