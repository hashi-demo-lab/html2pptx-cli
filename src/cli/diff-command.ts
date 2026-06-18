import fs from 'node:fs/promises';
import path from 'node:path';
import { runFullSlideDiff } from '../diff/full-slide.js';
import { formatReportSummary, writeDiffReport } from '../diff/report.js';
import { isRendererAvailable } from '../render/pptx-to-png.js';
import { EXIT_CODES } from './exit-codes.js';

export interface DiffOptions {
  threshold?: string;
  keep?: string;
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
  const htmlPath = path.resolve(html);
  const pptxPath = path.resolve(pptx);

  if (!(await fileExists(htmlPath))) {
    console.error(`diff: HTML file not found: ${htmlPath}`);
    return EXIT_CODES.CONTRACT;
  }

  if (!(await fileExists(pptxPath))) {
    console.error(`diff: PPTX file not found: ${pptxPath}`);
    return EXIT_CODES.CONTRACT;
  }

  const maxDiffPixelRatio = Number.parseFloat(options.threshold ?? '0.01');
  if (Number.isNaN(maxDiffPixelRatio) || maxDiffPixelRatio < 0) {
    console.error('diff: invalid --threshold value (expected non-negative number)');
    return EXIT_CODES.CONTRACT;
  }

  if (!(await isRendererAvailable())) {
    console.error(
      'diff: PPTX renderer unavailable. Install LibreOffice (soffice) and Ghostscript (gs).',
    );
    console.error('  macOS: brew install --cask libreoffice && brew install ghostscript');
    console.error('  Linux: apt install libreoffice ghostscript');
    return EXIT_CODES.BROWSER;
  }

  try {
    const report = await runFullSlideDiff(
      { htmlPath, pptxPath },
      { maxDiffPixelRatio, keepDir: options.keep },
    );

    console.log(formatReportSummary(report));

    if (options.keep) {
      await writeDiffReport(report, options.keep);
      console.log(`Artifacts written to ${path.resolve(options.keep)}`);
    }

    return report.pass ? EXIT_CODES.SUCCESS : EXIT_CODES.DIFF;
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);

    if (/LibreOffice|soffice|Ghostscript|\bgs\b/i.test(message)) {
      console.error(message);
      return EXIT_CODES.BROWSER;
    }

    if (/Deck contract|no <section class="slide">/i.test(message)) {
      console.error(message);
      return EXIT_CODES.CONTRACT;
    }

    console.error(message);
    return EXIT_CODES.CONVERSION;
  }
}
