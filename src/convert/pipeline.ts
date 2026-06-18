import fs from 'node:fs/promises';
import fsSync from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import type { PmlPackage, PmlPart } from 'openxmlsdkts';
import { BrowserSession, type BrowserSessionOptions } from '../browser/context.js';
import { prepareExportEnvironment } from '../browser/export-prep.js';
import { navigateToSlide } from '../browser/slide-nav.js';
import { convertSlide } from '../compositor/assemble.js';
import { runFullSlideDiff } from '../diff/full-slide.js';
import { formatReportSummary, writeDiffReport } from '../diff/report.js';
import { RelationshipAllocator } from '../pptx/relationships.js';
import { addSlide, getFirstSlide } from '../pptx/slide.js';
import { SpTreeBuilder } from '../pptx/sp-tree.js';
import { openTemplate, writePackage } from '../pptx/template.js';
import { validatePptxOutput } from '../pptx/validate-output.js';
import { injectKnownContent } from '../text/content-inject.js';
import { DeckContractError, validateDeckContract } from '../validate/deck-contract.js';
import { EXIT_CODES } from '../cli/exit-codes.js';
import type { ConvertOptions } from '../cli/convert-command.js';
import { isTransientSlideError } from '../cli/errors.js';
import { getLogger } from '../logging/logger.js';
import { isRendererAvailable } from '../render/pptx-to-png.js';

/** Recycle browser context every N slides during long decks (0 disables). */
export const DEFAULT_CONTEXT_RECYCLE_INTERVAL = 10;

export interface ConvertPipelineOptions extends ConvertOptions {
  onProgress?: (message: string) => void;
  /** Cap per-layer LibreOffice diff work (ms); lower values speed integration tests. */
  perLayerDiffTimeoutMs?: number;
  /** Playwright browser channel (e.g. `'chromium'` for full Chrome headless). */
  browserChannel?: BrowserSessionOptions['channel'];
  /** Proactive browser recycle interval in slides (0 disables). */
  contextRecycleInterval?: number;
}

/** Backoff delays (ms) between slide conversion retries. */
export const SLIDE_RETRY_BACKOFF_MS = [500, 1000] as const;

/** Retries after the initial attempt before optionally recycling the browser session. */
export const SLIDE_MAX_RETRIES = 2;

function sleep(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

export async function withSlideRetry(
  attemptFn: () => Promise<void>,
  options: {
    recycleBrowser?: () => Promise<void>;
    onRetry?: (info: { attempt: number; delayMs: number; error: unknown }) => void;
  } = {},
): Promise<void> {
  let lastError: unknown;

  for (let attempt = 0; attempt <= SLIDE_MAX_RETRIES; attempt += 1) {
    if (attempt > 0) {
      const delayMs = SLIDE_RETRY_BACKOFF_MS[attempt - 1] ?? SLIDE_RETRY_BACKOFF_MS.at(-1)!;
      options.onRetry?.({ attempt, delayMs, error: lastError });
      await sleep(delayMs);
    }

    try {
      await attemptFn();
      return;
    } catch (err) {
      if (!isTransientSlideError(err)) {
        throw err;
      }
      lastError = err;
    }
  }

  if (options.recycleBrowser) {
    await options.recycleBrowser();
    try {
      await attemptFn();
      return;
    } catch (err) {
      if (!isTransientSlideError(err)) {
        throw err;
      }
      lastError = err;
    }
  }

  throw lastError instanceof Error ? lastError : new Error(String(lastError));
}

async function resolveOutputPath(inputPath: string, output?: string): Promise<string> {
  if (output) return path.resolve(output);
  const base = path.basename(inputPath, path.extname(inputPath));
  return path.join(path.dirname(path.resolve(inputPath)), `${base}.pptx`);
}

async function getSlidePartForIndex(
  pkg: PmlPackage,
  presentation: PmlPart,
  relAlloc: RelationshipAllocator,
  slideIndex: number,
): Promise<PmlPart> {
  if (slideIndex === 1) {
    return getFirstSlide(presentation);
  }
  return addSlide(pkg, presentation, relAlloc);
}

/** Full deck conversion pipeline (F1). */
export async function runConvertPipeline(
  input: string,
  options: ConvertPipelineOptions = {},
): Promise<number> {
  const log = getLogger().child({ component: 'convert' });
  const progress = options.onProgress ?? (() => {});

  let contract;
  try {
    contract = await validateDeckContract(input);
  } catch (err) {
    if (err instanceof DeckContractError) {
      log.error({ err: err.message }, 'deck contract validation failed');
      return EXIT_CODES.CONTRACT;
    }
    throw err;
  }

  const outputPath = await resolveOutputPath(contract.htmlPath, options.output);
  try {
    await fs.mkdir(path.dirname(outputPath), { recursive: true });
    await fs.access(path.dirname(outputPath), fsSync.constants.W_OK);
  } catch {
    log.error({ outputPath }, 'output path is not writable');
    return EXIT_CODES.CONVERSION;
  }

  const workDir = options.keep ?? (await fs.mkdtemp(path.join(os.tmpdir(), 'html2pptx-convert-')));
  if (options.keep) {
    await fs.mkdir(workDir, { recursive: true });
  }

  const pkg = await openTemplate();
  const presentation = await pkg.presentationPart();
  if (!presentation) {
    log.error({}, 'template missing presentation part');
    return EXIT_CODES.CONVERSION;
  }

  const relAlloc = await RelationshipAllocator.fromPackage(pkg);
  const session = new BrowserSession({
    allowNetwork: options.allowNetwork,
    channel: options.browserChannel,
  });
  const deckUrl = session.resolveDeckUrl(contract.htmlPath, contract.inputDir);
  const contextRecycleInterval = options.contextRecycleInterval ?? DEFAULT_CONTEXT_RECYCLE_INTERVAL;

  const convertOneSlide = async (slideNumber: number): Promise<void> => {
    const slideLog = log.child({ slide: slideNumber, slideCount: contract.slideCount });
    const started = Date.now();
    await navigateToSlide(session.page, deckUrl, slideNumber);
    await prepareExportEnvironment(session.page);
    await injectKnownContent(session.page);

    const slidePart = await getSlidePartForIndex(pkg, presentation, relAlloc, slideNumber);
    const builder = await SpTreeBuilder.create(pkg, slidePart, relAlloc);

    await convertSlide(session.page, slidePart, builder, {
      workDir: path.join(workDir, `slide-${slideNumber}`),
      timeoutMs: options.perLayerDiffTimeoutMs,
      onLayerDecision: (d) => {
        slideLog.debug(
          {
            layer: d.layerId,
            outcome: d.outcome,
            reason: d.reason,
            diffPixelRatio: d.diffPixelRatio,
          },
          'layer decision',
        );
        if (options.keep) {
          progress(`  layer ${d.layerId}: ${d.outcome}${d.reason ? ` (${d.reason})` : ''}`);
        }
      },
    });

    await builder.finalize();
    slideLog.info({ durationMs: Date.now() - started }, 'slide converted');
  };

  try {
    await session.launch();
    await session.setupFileSandbox(contract.inputDir);

    for (let slideNumber = 1; slideNumber <= contract.slideCount; slideNumber += 1) {
      progress(`Slide ${slideNumber}/${contract.slideCount}`);
      await withSlideRetry(() => convertOneSlide(slideNumber), {
        onRetry: ({ attempt, delayMs, error }) => {
          log.warn(
            {
              slide: slideNumber,
              attempt,
              delayMs,
              err: error instanceof Error ? error.message : String(error),
            },
            'transient failure, retrying slide conversion',
          );
          progress(`  slide ${slideNumber}: transient failure, retry ${attempt} in ${delayMs}ms`);
        },
        recycleBrowser: async () => {
          log.warn({ slide: slideNumber }, 'recycling browser session');
          progress(`  slide ${slideNumber}: recycling browser session`);
          await session.recycle();
          await session.setupFileSandbox(contract.inputDir);
        },
      });

      if (
        contextRecycleInterval > 0
        && slideNumber % contextRecycleInterval === 0
        && slideNumber < contract.slideCount
      ) {
        log.info({ slide: slideNumber, interval: contextRecycleInterval }, 'proactive browser recycle');
        progress(`  proactive browser recycle after slide ${slideNumber}`);
        await session.recycle();
        await session.setupFileSandbox(contract.inputDir);
      }
    }
  } finally {
    await session.close();
  }

  try {
    await writePackage(pkg, outputPath);
  } catch (err) {
    log.error({ err: (err as Error).message, outputPath }, 'failed to write PPTX');
    return EXIT_CODES.CONVERSION;
  }

  const validation = await validatePptxOutput(outputPath);
  if (!validation.ok) {
    log.error({ err: validation.message, outputPath }, 'output PPTX failed validation');
    if (!options.keep) {
      await fs.rm(outputPath, { force: true }).catch(() => undefined);
    }
    return EXIT_CODES.CONVERSION;
  }

  log.info({ outputPath }, 'wrote PPTX');

  if (!options.keep) {
    await fs.rm(workDir, { recursive: true, force: true }).catch((err) => {
      log.debug({ workDir, err: (err as Error).message }, 'cleanup failed');
    });
  }

  if (options.check) {
    const maxDiffPixelRatio = Number.parseFloat(options.threshold ?? '0.01');
    if (Number.isNaN(maxDiffPixelRatio) || maxDiffPixelRatio < 0) {
      log.error({}, 'invalid --threshold value (expected non-negative number)');
      return EXIT_CODES.CONTRACT;
    }

    if (!(await isRendererAvailable())) {
      log.error({}, 'PPTX renderer unavailable for --check');
      log.error({}, 'Install LibreOffice (soffice) and Ghostscript (gs)');
      log.error({}, 'macOS: brew install --cask libreoffice && brew install ghostscript');
      log.error({}, 'Linux: apt install libreoffice ghostscript');
      return EXIT_CODES.BROWSER;
    }

    try {
      const report = await runFullSlideDiff(
        { htmlPath: contract.htmlPath, pptxPath: outputPath },
        { maxDiffPixelRatio, keepDir: options.keep, allowNetwork: options.allowNetwork },
      );
      log.info({ pass: report.pass, slideCount: report.slides.length }, formatReportSummary(report));
      if (options.keep) {
        await writeDiffReport(report, options.keep);
      }
      if (!report.pass) {
        return EXIT_CODES.DIFF;
      }
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      if (/LibreOffice|soffice|Ghostscript|\bgs\b/i.test(message)) {
        log.error({ err: message }, '--check failed');
        return EXIT_CODES.BROWSER;
      }
      log.error({ err: message }, '--check failed');
      return EXIT_CODES.DIFF;
    }
  }

  return EXIT_CODES.SUCCESS;
}
