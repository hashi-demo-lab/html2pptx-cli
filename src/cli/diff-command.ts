import fs from 'node:fs/promises';
import path from 'node:path';
import type { BrowserSessionOptions } from '../browser/context.js';
import { runFullSlideDiff } from '../diff/full-slide.js';
import { formatReportSummary, writeDiffReport } from '../diff/report.js';
import { getLogger, classifyError, ERROR_TYPE, logError } from '../logging/logger.js';
import { isRendererAvailable } from '../render/pptx-to-png.js';
import { EXIT_CODES } from './exit-codes.js';
import { isBrowserError, isRendererCircuitOpenError } from './errors.js';

export interface DiffOptions {
  threshold?: string;
  keep?: string;
  allowNetwork?: boolean;
  browserChannel?: string;
}

async function fileExists(filePath: string): Promise<boolean> {
  try {
    await fs.access(filePath);
    return true;
  } catch {
    return false;
  }
}

/** Visual diff HTML deck against an exported PPTX (F2 / U7) */
export async function runDiffCommand(
  html: string,
  pptx: string,
  options: DiffOptions,
): Promise<number> {
  const log = getLogger().child({ component: 'diff' });
  const htmlPath = path.resolve(html);
  const pptxPath = path.resolve(pptx);

  if (!(await fileExists(htmlPath))) {
    logError(log, ERROR_TYPE.IO_INPUT, { htmlPath }, 'HTML file not found');
    return EXIT_CODES.CONTRACT;
  }

  if (!(await fileExists(pptxPath))) {
    logError(log, ERROR_TYPE.IO_INPUT, { pptxPath }, 'PPTX file not found');
    return EXIT_CODES.CONTRACT;
  }

  const maxDiffPixelRatio = Number.parseFloat(options.threshold ?? '0.01');
  if (Number.isNaN(maxDiffPixelRatio) || maxDiffPixelRatio < 0) {
    logError(
      log,
      ERROR_TYPE.CONTRACT_DECK,
      { threshold: options.threshold },
      'invalid --threshold value (expected non-negative number)',
    );
    return EXIT_CODES.CONTRACT;
  }

  if (!(await isRendererAvailable())) {
    logError(log, ERROR_TYPE.SUBPROCESS_LIBREOFFICE, {}, 'PPTX renderer unavailable');
    log.error({}, 'Install LibreOffice (soffice) and Ghostscript (gs)');
    log.error({}, 'macOS: brew install --cask libreoffice && brew install ghostscript');
    log.error({}, 'Linux: apt install libreoffice ghostscript');
    return EXIT_CODES.BROWSER;
  }

  try {
    const report = await runFullSlideDiff(
      { htmlPath, pptxPath },
      {
        maxDiffPixelRatio,
        keepDir: options.keep,
        allowNetwork: options.allowNetwork,
        browserChannel: options.browserChannel as BrowserSessionOptions['channel'],
      },
    );

    log.info({ pass: report.pass, slideCount: report.slides.length }, formatReportSummary(report));

    if (options.keep) {
      await writeDiffReport(report, options.keep);
      log.info({ keepDir: path.resolve(options.keep) }, 'artifacts written');
    }

    if (!report.pass) {
      logError(log, ERROR_TYPE.DIFF_THRESHOLD, { pass: report.pass }, 'visual diff threshold exceeded');
    }

    return report.pass ? EXIT_CODES.SUCCESS : EXIT_CODES.DIFF;
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    const errorType = classifyError(err);

    if (isRendererCircuitOpenError(err) || isBrowserError(err)) {
      logError(log, errorType, { err: message }, 'diff failed');
      return EXIT_CODES.BROWSER;
    }

    if (/LibreOffice|soffice|Ghostscript|\bgs\b/i.test(message)) {
      logError(log, errorType, { err: message }, 'diff failed');
      return EXIT_CODES.BROWSER;
    }

    if (/Deck contract|no <section class="slide">/i.test(message)) {
      logError(log, errorType, { err: message }, 'diff failed');
      return EXIT_CODES.CONTRACT;
    }

    logError(log, errorType, { err: message }, 'diff failed');
    return EXIT_CODES.CONVERSION;
  }
}
