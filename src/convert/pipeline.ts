import fs from 'node:fs/promises';
import fsSync from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import type { PmlPackage, PmlPart } from 'openxmlsdkts';
import { BrowserSession } from '../browser/context.js';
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
import { isRendererAvailable } from '../render/pptx-to-png.js';

export interface ConvertPipelineOptions extends ConvertOptions {
  onProgress?: (message: string) => void;
  /** Cap per-layer LibreOffice diff work (ms); lower values speed integration tests. */
  perLayerDiffTimeoutMs?: number;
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
  const log = options.onProgress ?? (() => {});

  let contract;
  try {
    contract = await validateDeckContract(input);
  } catch (err) {
    if (err instanceof DeckContractError) {
      console.error(err.message);
      return EXIT_CODES.CONTRACT;
    }
    throw err;
  }

  const outputPath = await resolveOutputPath(contract.htmlPath, options.output);
  try {
    await fs.mkdir(path.dirname(outputPath), { recursive: true });
    await fs.access(path.dirname(outputPath), fsSync.constants.W_OK);
  } catch {
    console.error(`convert: output path is not writable: ${outputPath}`);
    return EXIT_CODES.CONVERSION;
  }

  const workDir = options.keep ?? (await fs.mkdtemp(path.join(os.tmpdir(), 'html2pptx-convert-')));
  if (options.keep) {
    await fs.mkdir(workDir, { recursive: true });
  }

  const pkg = await openTemplate();
  const presentation = await pkg.presentationPart();
  if (!presentation) {
    console.error('convert: template missing presentation part');
    return EXIT_CODES.CONVERSION;
  }

  const relAlloc = await RelationshipAllocator.fromPackage(pkg);
  const session = new BrowserSession();
  const deckUrl = session.resolveDeckUrl(contract.htmlPath, contract.inputDir);

  const convertOneSlide = async (slideNumber: number): Promise<void> => {
    await navigateToSlide(session.page, deckUrl, slideNumber);
    await prepareExportEnvironment(session.page);
    await injectKnownContent(session.page);

    const slidePart = await getSlidePartForIndex(pkg, presentation, relAlloc, slideNumber);
    const builder = await SpTreeBuilder.create(pkg, slidePart, relAlloc);

    await convertSlide(session.page, slidePart, builder, {
      workDir: path.join(workDir, `slide-${slideNumber}`),
      timeoutMs: options.perLayerDiffTimeoutMs,
      onLayerDecision: (d) => {
        if (options.keep) {
          log(`  layer ${d.layerId}: ${d.outcome}${d.reason ? ` (${d.reason})` : ''}`);
        }
      },
    });

    await builder.finalize();
  };

  try {
    await session.launch();
    await session.setupFileSandbox(contract.inputDir);

    for (let slideNumber = 1; slideNumber <= contract.slideCount; slideNumber += 1) {
      log(`Slide ${slideNumber}/${contract.slideCount}`);
      await withSlideRetry(() => convertOneSlide(slideNumber), {
        onRetry: ({ attempt, delayMs }) => {
          log(`  slide ${slideNumber}: transient failure, retry ${attempt} in ${delayMs}ms`);
        },
        recycleBrowser: async () => {
          log(`  slide ${slideNumber}: recycling browser session`);
          await session.recycle();
          await session.setupFileSandbox(contract.inputDir);
        },
      });
    }
  } finally {
    await session.close();
  }

  try {
    await writePackage(pkg, outputPath);
  } catch (err) {
    console.error(`convert: failed to write PPTX: ${(err as Error).message}`);
    return EXIT_CODES.CONVERSION;
  }

  const validation = await validatePptxOutput(outputPath);
  if (!validation.ok) {
    console.error(`convert: output PPTX failed validation: ${validation.message}`);
    if (!options.keep) {
      await fs.rm(outputPath, { force: true }).catch(() => undefined);
    }
    return EXIT_CODES.CONVERSION;
  }

  console.log(`Wrote ${outputPath}`);

  if (!options.keep) {
    await fs.rm(workDir, { recursive: true, force: true }).catch((err) => {
      console.debug(`convert: cleanup failed for ${workDir}: ${(err as Error).message}`);
    });
  }

  if (options.check) {
    const maxDiffPixelRatio = Number.parseFloat(options.threshold ?? '0.01');
    if (Number.isNaN(maxDiffPixelRatio) || maxDiffPixelRatio < 0) {
      console.error('convert: invalid --threshold value (expected non-negative number)');
      return EXIT_CODES.CONTRACT;
    }

    if (!(await isRendererAvailable())) {
      console.error(
        'convert --check: PPTX renderer unavailable. Install LibreOffice (soffice) and Ghostscript (gs).',
      );
      console.error('  macOS: brew install --cask libreoffice && brew install ghostscript');
      console.error('  Linux: apt install libreoffice ghostscript');
      return EXIT_CODES.BROWSER;
    }

    try {
      const report = await runFullSlideDiff(
        { htmlPath: contract.htmlPath, pptxPath: outputPath },
        { maxDiffPixelRatio, keepDir: options.keep },
      );
      console.log(formatReportSummary(report));
      if (options.keep) {
        await writeDiffReport(report, options.keep);
      }
      if (!report.pass) {
        return EXIT_CODES.DIFF;
      }
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      if (/LibreOffice|soffice|Ghostscript|\bgs\b/i.test(message)) {
        console.error(`convert --check failed: ${message}`);
        return EXIT_CODES.BROWSER;
      }
      console.error(`convert --check failed: ${message}`);
      return EXIT_CODES.DIFF;
    }
  }

  return EXIT_CODES.SUCCESS;
}
