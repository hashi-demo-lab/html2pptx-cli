import fs from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { chromium, type Browser, type BrowserContext, type LaunchOptions, type Page } from 'playwright';
import { STAGE_HEIGHT_PX, STAGE_WIDTH_PX } from '../coords.js';
import { getLogger } from '../logging/logger.js';

/** Chromium args for deterministic CI rendering */
export const CI_CHROMIUM_ARGS = [
  '--disable-gpu',
  '--force-color-profile=srgb',
  '--font-render-hinting=none',
  '--disable-font-subpixel-positioning',
  '--disable-lcd-text',
  '--disable-skia-runtime-opts',
] as const;

const LAUNCH_TIMEOUT_MS = 60_000;

export interface BrowserSessionOptions {
  /** When false (default), block http(s):// requests in addition to out-of-dir file:// URLs. */
  allowNetwork?: boolean;
  /** Playwright channel (e.g. `'chromium'` for full Chrome headless vs headless-shell). */
  channel?: LaunchOptions['channel'];
}

/**
 * Device pixel ratio for all raster capture. 3x is ~260 DPI on a 13.333in slide.
 * Do not lower this to control file size - embed <img> sources directly and
 * deduplicate identical media parts instead, which costs no quality at all.
 */
const RASTER_DEVICE_SCALE = 3;

export class BrowserSession {
  private browser: Browser | null = null;
  private context: BrowserContext | null = null;
  private _page: Page | null = null;
  private tracingActive = false;

  constructor(private readonly options: BrowserSessionOptions = {}) {}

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
        ...(this.options.channel ? { channel: this.options.channel } : {}),
      });
      this.context = await this.browser.newContext({
        viewport: { width: STAGE_WIDTH_PX, height: STAGE_HEIGHT_PX },
        // Rasters (logos, diagrams, backgrounds) land on a 13.333in slide, so a 1x
        // capture is roughly 96 DPI and reads as soft or blocky beside the native
        // text next to it. Capture at 3x (~260 DPI). This is a REAL high-DPI
        // render, unlike the previous nearest-neighbour upscale of a 1x crop,
        // which added file size without adding detail.
        deviceScaleFactor: RASTER_DEVICE_SCALE,
        serviceWorkers: 'block',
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
      if (url.startsWith('http://') || url.startsWith('https://')) {
        if (!this.options.allowNetwork) {
          await route.abort('blockedbyclient');
          return;
        }
        await route.continue();
        return;
      }

      if (!url.startsWith('file://')) {
        await route.continue();
        return;
      }

      try {
        const filePath = fileURLToPath(url);
        // A transient fs error here (EMFILE under subprocess load) is fatal to
        // the whole convert: the abort fails the slide navigation, retries hit
        // the same window, and the run dies leaving a stale output. Retry the
        // realpath briefly before treating the file as unresolvable.
        let resolved: string | undefined;
        for (let attempt = 0; ; attempt += 1) {
          try {
            resolved = await fs.realpath(filePath);
            break;
          } catch (err) {
            const code = (err as NodeJS.ErrnoException).code;
            const transient = code !== 'ENOENT' && code !== 'EACCES';
            if (!transient || attempt >= 2) throw err;
            await new Promise((r) => setTimeout(r, 25 * (attempt + 1)));
          }
        }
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

  /** Start Playwright trace recording for the active browser context. */
  async startTracing(): Promise<void> {
    if (!this.context || this.tracingActive) {
      return;
    }
    await this.context.tracing.start({ screenshots: true, snapshots: true, sources: true });
    this.tracingActive = true;
  }

  /** Stop trace recording; pass `path` to persist `trace.zip`, omit to discard. */
  async stopTracing(options: { path?: string } = {}): Promise<void> {
    if (!this.context || !this.tracingActive) {
      return;
    }
    if (options.path) {
      await this.context.tracing.stop({ path: options.path });
    } else {
      await this.context.tracing.stop();
    }
    this.tracingActive = false;
  }

  /** Close and relaunch Chromium (reuse after repeated transient slide failures). */
  async recycle(): Promise<void> {
    const resumeTracing = this.tracingActive;
    await this.close();
    await this.launch();
    if (resumeTracing) {
      await this.startTracing();
    }
  }

  async close(): Promise<void> {
    const log = getLogger().child({ component: 'BrowserSession' });
    await this._page?.close().catch((err) => {
      log.debug({ err: (err as Error).message }, 'page close failed');
    });
    await this.context?.close().catch((err) => {
      log.debug({ err: (err as Error).message }, 'context close failed');
    });
    await this.browser?.close().catch((err) => {
      log.debug({ err: (err as Error).message }, 'browser close failed');
    });
    this._page = null;
    this.context = null;
    this.browser = null;
    this.tracingActive = false;
  }

  /** Resolve an HTML path to a file:// URL relative to the input directory */
  resolveDeckUrl(htmlPath: string, inputDir: string): string {
    const absolute = path.isAbsolute(htmlPath)
      ? htmlPath
      : path.resolve(inputDir, htmlPath);
    return pathToFileURL(absolute).href;
  }
}
