import * as cheerio from 'cheerio';
import crypto from 'node:crypto';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import pixelmatch from 'pixelmatch';
import { PNG } from 'pngjs';
import { screenshotStage } from '../browser/capture.js';
import { BrowserSession, type BrowserSessionOptions } from '../browser/context.js';
import { prepareExportEnvironment } from '../browser/export-prep.js';
import { navigateToSlide } from '../browser/slide-nav.js';
import { withSlideRetry } from '../convert/pipeline.js';
import { getLogger } from '../logging/logger.js';
import { renderPptxToPngs } from '../render/pptx-to-png.js';
import { type DiffReport, type SlideDiffResult, buildDiffReport } from './report.js';


/** KTD10 per-pixel color tolerance */
export const DEFAULT_PIXELMATCH_THRESHOLD = 0.1;

/** KTD10 full-slide gate: max fraction of differing pixels */
export const DEFAULT_FULL_SLIDE_MAX_DIFF_RATIO = 0.01;
/** @deprecated Renamed to {@link DEFAULT_FULL_SLIDE_MAX_DIFF_RATIO}. */
export const DEFAULT_MAX_DIFF_PIXEL_RATIO = DEFAULT_FULL_SLIDE_MAX_DIFF_RATIO;

export interface ComparePngOptions {
  threshold?: number;
  maxDiffPixelRatio?: number;
  includeDiffImage?: boolean;
}

export interface ComparePngResult {
  pass: boolean;
  diffPixels: number;
  totalPixels: number;
  diffPixelRatio: number;
  diffPng?: Buffer;
}

export interface FullSlideDiffOptions {
  threshold?: number;
  maxDiffPixelRatio?: number;
  keepDir?: string;
  allowNetwork?: boolean;
  browserChannel?: BrowserSessionOptions['channel'];
}

export interface FullSlideDiffInput {
  htmlPath: string;
  pptxPath: string;
}

function slugify(name: string): string {
  return name
    .toLowerCase()
    .replace(/&amp;/g, 'and')
    .replace(/[^a-z0-9]+/g, '-')
    .replace(/^-+|-+$/g, '')
    .slice(0, 48) || 'slide';
}


/** Parse `data-name` from each `<section class="slide">` inside `#stage` (matches deck contract). */
export function parseSlideNamesFromHtml(html: string): string[] {
  const $ = cheerio.load(html);
  const names: string[] = [];
  $('#stage section.slide').each((_, el) => {
    const name = $(el).attr('data-name');
    names.push(name ?? '');
  });
  return names;
}

/** Compare two PNG buffers with pixelmatch (KTD10 two-knob gate) */
export function comparePngBuffers(
  reference: Buffer,
  actual: Buffer,
  options: ComparePngOptions = {},
): ComparePngResult {
  const img1 = PNG.sync.read(reference);
  const img2 = PNG.sync.read(actual);
  const threshold = options.threshold ?? DEFAULT_PIXELMATCH_THRESHOLD;
  const maxDiffPixelRatio = options.maxDiffPixelRatio ?? DEFAULT_FULL_SLIDE_MAX_DIFF_RATIO;

  if (img1.width !== img2.width || img1.height !== img2.height) {
    const totalPixels = Math.max(img1.width * img1.height, img2.width * img2.height);
    return {
      pass: false,
      diffPixels: totalPixels,
      totalPixels,
      diffPixelRatio: 1,
    };
  }

  const { width, height } = img1;
  const totalPixels = width * height;
  const diff = options.includeDiffImage ? new PNG({ width, height }) : null;
  const diffPixels = pixelmatch(
    img1.data,
    img2.data,
    diff?.data ?? undefined,
    width,
    height,
    { threshold },
  );
  const diffPixelRatio = totalPixels === 0 ? 0 : diffPixels / totalPixels;

  return {
    pass: diffPixelRatio <= maxDiffPixelRatio,
    diffPixels,
    totalPixels,
    diffPixelRatio,
    diffPng: diff ? PNG.sync.write(diff) : undefined,
  };
}

// Browser reference renders depend only on the fixture HTML, not the PPTX, so
// they are identical across iterations. Cache them (shared across worktrees) so a
// diff only re-runs LibreOffice. Bump CACHE_VERSION if the capture changes.
const BROWSER_REF_CACHE_VERSION = '1';

async function browserRefCacheDir(
  resolvedHtml: string,
  slideCount: number,
  channel: string | undefined,
): Promise<string | null> {
  if (process.env.HTML2PPTX_NO_BROWSER_CACHE) return null;
  try {
    const html = await fs.readFile(resolvedHtml);
    const key = crypto
      .createHash('sha256')
      .update(`${BROWSER_REF_CACHE_VERSION}\0${slideCount}\0${channel ?? ''}\0`)
      .update(html)
      .digest('hex')
      .slice(0, 16);
    return path.join(os.tmpdir(), 'html2pptx-browser-ref-cache', key);
  } catch {
    return null;
  }
}

async function readBrowserRefCache(dir: string, slideCount: number): Promise<Buffer[] | null> {
  try {
    const buffers: Buffer[] = [];
    for (let i = 1; i <= slideCount; i++) {
      buffers.push(await fs.readFile(path.join(dir, `slide-${i}.png`)));
    }
    return buffers;
  } catch {
    return null;
  }
}

async function writeBrowserRefCache(dir: string, buffers: Buffer[]): Promise<void> {
  try {
    await fs.mkdir(dir, { recursive: true });
    await Promise.all(buffers.map((b, i) => fs.writeFile(path.join(dir, `slide-${i + 1}.png`), b)));
  } catch {
    // caching is best-effort
  }
}

async function captureBrowserReferencePngs(
  htmlPath: string,
  slideCount: number,
  options: { allowNetwork?: boolean; browserChannel?: BrowserSessionOptions['channel'] } = {},
): Promise<Buffer[]> {
  const log = getLogger().child({ component: 'full-slide-diff' });
  const resolvedHtml = path.resolve(htmlPath);
  const inputDir = path.dirname(resolvedHtml);

  const cacheDir = await browserRefCacheDir(resolvedHtml, slideCount, options.browserChannel);
  if (cacheDir) {
    const cached = await readBrowserRefCache(cacheDir, slideCount);
    if (cached) {
      log.info({ slideCount, cacheDir }, 'browser reference cache hit');
      return cached;
    }
  }

  const session = new BrowserSession({
    allowNetwork: options.allowNetwork,
    channel: options.browserChannel,
  });

  try {
    await session.launch();
    await session.setupFileSandbox(inputDir);
    const deckUrl = session.resolveDeckUrl(resolvedHtml, inputDir);
    const buffers: Buffer[] = [];

    for (let slideNumber = 1; slideNumber <= slideCount; slideNumber++) {
      let png: Buffer | undefined;
      const slideLog = log.child({ slide: slideNumber, slideCount });
      const started = Date.now();

      await withSlideRetry(
        async () => {
          await navigateToSlide(session.page, deckUrl, slideNumber);
          await prepareExportEnvironment(session.page);
          png = await screenshotStage(session.page);
        },
        {
          onRetry: ({ attempt, delayMs, error }) => {
            slideLog.warn(
              {
                attempt,
                delayMs,
                err: error instanceof Error ? error.message : String(error),
              },
              'transient browser failure, retrying slide capture',
            );
          },
          recycleBrowser: async () => {
            slideLog.warn({}, 'recycling browser session after repeated failures');
            await session.recycle();
            await session.setupFileSandbox(inputDir);
          },
        },
      );

      slideLog.info({ durationMs: Date.now() - started }, 'browser reference captured');
      buffers.push(png!);
    }

    if (cacheDir) await writeBrowserRefCache(cacheDir, buffers);
    return buffers;
  } finally {
    await session.close();
  }
}

/**
 * Full-slide visual diff: browser reference PNGs (U2) vs PPTX renders (U3.5).
 * Returns a per-slide pass/fail report; writes artifacts when `keepDir` is set.
 */
export async function runFullSlideDiff(
  input: FullSlideDiffInput,
  options: FullSlideDiffOptions = {},
): Promise<DiffReport> {
  const htmlPath = path.resolve(input.htmlPath);
  const pptxPath = path.resolve(input.pptxPath);
  const threshold = options.threshold ?? DEFAULT_PIXELMATCH_THRESHOLD;
  const maxDiffPixelRatio = options.maxDiffPixelRatio ?? DEFAULT_FULL_SLIDE_MAX_DIFF_RATIO;
  const keepDir = options.keepDir;

  const html = await fs.readFile(htmlPath, 'utf8');
  const slideNames = parseSlideNamesFromHtml(html);
  if (slideNames.length === 0) {
    throw new Error('Deck contract violation: no <section class="slide"> elements found');
  }

  const workDir = keepDir ?? (await fs.mkdtemp(path.join(os.tmpdir(), 'html2pptx-diff-')));
  const selfCreatedWorkDir = !keepDir;
  const pptxRenderDir = path.join(workDir, 'pptx');
  await fs.mkdir(workDir, { recursive: true });
  await fs.mkdir(pptxRenderDir, { recursive: true });

  try {
    const browserPngs = await captureBrowserReferencePngs(htmlPath, slideNames.length, {
      allowNetwork: options.allowNetwork,
      browserChannel: options.browserChannel,
    });
    const pptxPngPaths = await renderPptxToPngs(pptxPath, pptxRenderDir);

    if (pptxPngPaths.length !== slideNames.length) {
      throw new Error(
        `Slide count mismatch: HTML has ${slideNames.length} slides, PPTX rendered ${pptxPngPaths.length}`,
      );
    }

    const slides: SlideDiffResult[] = [];

    for (let i = 0; i < slideNames.length; i++) {
      const index = i + 1;
      const name = slideNames[i];
      const pptxPng = await fs.readFile(pptxPngPaths[i]);
      const compare = comparePngBuffers(browserPngs[i], pptxPng, {
        threshold,
        maxDiffPixelRatio,
        includeDiffImage: Boolean(keepDir),
      });

      const slidePrefix = `slide-${String(index).padStart(2, '0')}-${slugify(name)}`;
      const artifactPaths = keepDir
        ? {
            browserPng: path.join(keepDir, `${slidePrefix}-browser.png`),
            pptxPng: path.join(keepDir, `${slidePrefix}-pptx.png`),
            diffPng: compare.diffPng ? path.join(keepDir, `${slidePrefix}-diff.png`) : undefined,
          }
        : {};

      if (keepDir) {
        await fs.writeFile(artifactPaths.browserPng!, browserPngs[i]);
        await fs.writeFile(artifactPaths.pptxPng!, pptxPng);
        if (compare.diffPng && artifactPaths.diffPng) {
          await fs.writeFile(artifactPaths.diffPng, compare.diffPng);
        }
      }

      slides.push({
        index,
        name,
        pass: compare.pass,
        diffPixels: compare.diffPixels,
        totalPixels: compare.totalPixels,
        diffPixelRatio: compare.diffPixelRatio,
        ...artifactPaths,
      });
    }

    return buildDiffReport({
      html: htmlPath,
      pptx: pptxPath,
      threshold,
      maxDiffPixelRatio,
      slides,
    });
  } finally {
    if (selfCreatedWorkDir) {
      await fs.rm(workDir, { recursive: true, force: true }).catch((err) => {
        getLogger().child({ component: 'full-slide-diff' }).debug(
          { workDir, err: (err as Error).message },
          'cleanup failed',
        );
      });
    }
  }
}
