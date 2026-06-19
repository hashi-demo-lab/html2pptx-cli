import { describe, it, expect } from 'vitest';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { PNG } from 'pngjs';
import {
  comparePngBuffers,
  parseSlideNamesFromHtml,
} from '../../src/diff/full-slide.js';
import {
  buildDiffReport,
  formatReportSummary,
  reportToJson,
} from '../../src/diff/report.js';
import { countSlidesFromHtml, SAMPLE_SLIDE_COUNT } from '../../src/browser/slide-nav.js';

const here = path.dirname(fileURLToPath(import.meta.url));
const fixtureHtml = path.resolve(here, '../../fixtures/sample-deck/index.html');
// The sample deck is a local-only (gitignored) fixture, so it is absent in CI and
// fresh clones — skip the tests that read it there rather than hard-failing.
const hasDeck = fs.existsSync(fixtureHtml);

function solidPng(width: number, height: number, r: number, g: number, b: number): Buffer {
  const png = new PNG({ width, height });
  for (let i = 0; i < png.data.length; i += 4) {
    png.data[i] = r;
    png.data[i + 1] = g;
    png.data[i + 2] = b;
    png.data[i + 3] = 255;
  }
  return PNG.sync.write(png);
}

describe('full-slide diff helpers', () => {
  it.skipIf(!hasDeck)('parses slide names from sample deck fixture', () => {
    const html = fs.readFileSync(fixtureHtml, 'utf8');
    const names = parseSlideNamesFromHtml(html);

    expect(names).toHaveLength(SAMPLE_SLIDE_COUNT);
    expect(names[0]).toBe('Title');
    expect(countSlidesFromHtml(html)).toBe(names.length);
  });

  it('ignores section.slide elements outside #stage', () => {
    const html = `<html><body>
      <section class="slide" data-name="stray"></section>
      <div id="stage" style="width:1280px;height:720px">
        <section class="slide" data-name="inside"></section>
      </div>
    </body></html>`;
    const names = parseSlideNamesFromHtml(html);
    expect(names).toEqual(['inside']);
  });

  it('fails comparison when dimensions differ', () => {
    const a = solidPng(100, 50, 1, 2, 3);
    const b = solidPng(100, 51, 1, 2, 3);
    const result = comparePngBuffers(a, b);

    expect(result.pass).toBe(false);
    expect(result.diffPixelRatio).toBe(1);
  });

  it('builds a report with per-slide pass/fail summary', () => {
    const report = buildDiffReport({
      html: '/deck/index.html',
      pptx: '/deck/out.pptx',
      threshold: 0.1,
      maxDiffPixelRatio: 0.01,
      slides: [
        {
          index: 1,
          name: 'Title',
          pass: true,
          diffPixels: 0,
          totalPixels: 921_600,
          diffPixelRatio: 0,
        },
        {
          index: 2,
          name: 'The Challenge',
          pass: false,
          diffPixels: 12_000,
          totalPixels: 921_600,
          diffPixelRatio: 12_000 / 921_600,
        },
      ],
    });

    expect(report.pass).toBe(false);
    expect(report.passed).toBe(1);
    expect(report.failed).toBe(1);

    const summary = formatReportSummary(report);
    expect(summary).toContain('FAIL (1/2 slides)');
    expect(summary).toContain('slide 1 "Title"');
    expect(summary).toContain('slide 2 "The Challenge"');

    const json = JSON.parse(reportToJson(report)) as { slides: { name: string }[] };
    expect(json.slides).toHaveLength(2);
    expect(json.slides[1].name).toBe('The Challenge');
  });
});
