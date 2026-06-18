import fs from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { chromium, type Browser, type BrowserContext, type Page } from 'playwright';
import { STAGE_HEIGHT_PX, STAGE_WIDTH_PX } from '../coords.js';

/** Chromium args for deterministic CI rendering */
export const CI_CHROMIUM_ARGS = ['--disable-gpu', '--force-color-profile=srgb'] as const;

const LAUNCH_TIMEOUT_MS = 60_000;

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

    try {
      this.browser = await chromium.launch({
        headless: true,
        args: [...CI_CHROMIUM_ARGS],
        timeout: LAUNCH_TIMEOUT_MS,
      });
      this.context = await this.browser.newContext({
        viewport: { width: STAGE_WIDTH_PX, height: STAGE_HEIGHT_PX },
        deviceScaleFactor: 1,
      });
      this._page = await this.context.newPage();
    } catch (err) {
      await this.close();
      const message = err instanceof Error ? err.message : String(err);
      throw new Error(`Browser launch failed: ${message}`);
    }
  }

  /**
   * Block file:// requests outside the deck input directory (defense in depth with validateAssetRefs).
   */
  async setupFileSandbox(inputDir: string): Promise<void> {
    const root = await fs.realpath(path.resolve(inputDir));
    const page = this.page;

    await page.route('**/*', async (route) => {
      const url = route.request().url();
      if (!url.startsWith('file://')) {
        await route.continue();
        return;
      }

      try {
        const filePath = fileURLToPath(url);
        const resolved = await fs.realpath(filePath);
        const relative = path.relative(root, resolved);
        if (relative.startsWith('..') || path.isAbsolute(relative)) {
          await route.abort('blockedbyclient');
          return;
        }
      } catch {
        await route.abort('blockedbyclient');
        return;
      }

      await route.continue();
    });
  }

  /** Close and relaunch Chromium (reuse after repeated transient slide failures). */
  async recycle(): Promise<void> {
    await this.close();
    await this.launch();
  }

  async close(): Promise<void> {
    await this._page?.close().catch((err) => {
      console.debug(`BrowserSession: page close failed: ${(err as Error).message}`);
    });
    await this.context?.close().catch((err) => {
      console.debug(`BrowserSession: context close failed: ${(err as Error).message}`);
    });
    await this.browser?.close().catch((err) => {
      console.debug(`BrowserSession: browser close failed: ${(err as Error).message}`);
    });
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
