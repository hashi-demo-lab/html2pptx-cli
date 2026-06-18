import fs from 'node:fs/promises';
import path from 'node:path';

export interface SlideDiffResult {
  index: number;
  name: string;
  pass: boolean;
  diffPixels: number;
  totalPixels: number;
  diffPixelRatio: number;
  browserPng?: string;
  pptxPng?: string;
  diffPng?: string;
}

export interface DiffReport {
  html: string;
  pptx: string;
  threshold: number;
  maxDiffPixelRatio: number;
  slides: SlideDiffResult[];
  passed: number;
  failed: number;
  pass: boolean;
}

export interface BuildDiffReportInput {
  html: string;
  pptx: string;
  threshold: number;
  maxDiffPixelRatio: number;
  slides: SlideDiffResult[];
}

export function buildDiffReport(input: BuildDiffReportInput): DiffReport {
  const passed = input.slides.filter((s) => s.pass).length;
  const failed = input.slides.length - passed;

  return {
    html: input.html,
    pptx: input.pptx,
    threshold: input.threshold,
    maxDiffPixelRatio: input.maxDiffPixelRatio,
    slides: input.slides,
    passed,
    failed,
    pass: failed === 0,
  };
}

function formatPercent(ratio: number): string {
  return `${(ratio * 100).toFixed(3)}%`;
}

/** Human-readable summary for stdout */
export function formatReportSummary(report: DiffReport): string {
  const lines: string[] = [
    `Visual diff: ${report.pass ? 'PASS' : 'FAIL'} (${report.passed}/${report.slides.length} slides)`,
    `  HTML:  ${report.html}`,
    `  PPTX:  ${report.pptx}`,
    `  pixelmatch threshold: ${report.threshold}`,
    `  max diff pixel ratio: ${report.maxDiffPixelRatio}`,
    '',
  ];

  for (const slide of report.slides) {
    const status = slide.pass ? 'OK' : 'FAIL';
    lines.push(
      `  [${status}] slide ${slide.index} "${slide.name}": ${slide.diffPixels}/${slide.totalPixels} pixels (${formatPercent(slide.diffPixelRatio)})`,
    );
  }

  if (!report.pass) {
    lines.push('', `${report.failed} slide(s) exceeded the diff threshold.`);
  }

  return lines.join('\n');
}

export function reportToJson(report: DiffReport): string {
  return JSON.stringify(report, null, 2);
}

/** Write JSON + text summary to a keep directory */
export async function writeDiffReport(report: DiffReport, keepDir: string): Promise<void> {
  const resolved = path.resolve(keepDir);
  await fs.mkdir(resolved, { recursive: true });
  await fs.writeFile(path.join(resolved, 'report.json'), reportToJson(report));
  await fs.writeFile(path.join(resolved, 'report.txt'), formatReportSummary(report));
}
