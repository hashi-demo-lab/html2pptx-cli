import { chromium, type Browser, type BrowserContext, type Page } from 'playwright';
import path from 'node:path';
import { pathToFileURL } from 'node:url';
import { STAGE_HEIGHT_PX, STAGE_WIDTH_PX } from '../coords.js';

/** Chromium args for deterministic CI rendering */
export const CI_CHROMIUM_ARGS = ['--disable-gpu', '--force-color-profile=srgb'] as const;

export class BrowserSession {
  private browser: Browser | null = null;
  private context: BrowserContext | null = null;
  private _page: Page | null = null;

  get page(): Page {
    if (!this._page) {
      throw new Error('BrowserSession not launched — call launch() first');
    }
    return this._page;
  }

  async launch(): Promise<void> {
    if (this.browser) return;

    this.browser = await chromium.launch({
      headless: true,
      args: [...CI_CHROMIUM_ARGS],
    });
    this.context = await this.browser.newContext({
      viewport: { width: STAGE_WIDTH_PX, height: STAGE_HEIGHT_PX },
      deviceScaleFactor: 1,
    });
    this._page = await this.context.newPage();
  }

  async close(): Promise<void> {
    await this._page?.close().catch(() => {});
    await this.context?.close().catch(() => {});
    await this.browser?.close().catch(() => {});
    this._page = null;
    this.context = null;
    this.browser = null;
  }

  /** Resolve an HTML path to a file:// URL relative to the input directory */
  resolveDeckUrl(htmlPath: string, inputDir: string): string {
    const absolute = path.isAbsolute(htmlPath)
      ? htmlPath
      : path.resolve(inputDir, htmlPath);
    return pathToFileURL(absolute).href;
  }
}
