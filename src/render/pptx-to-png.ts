import { execFile } from 'node:child_process';
import fs from 'node:fs/promises';
import path from 'node:path';
import { promisify } from 'node:util';
import { STAGE_HEIGHT_PX, STAGE_WIDTH_PX } from '../coords.js';

const execFileAsync = promisify(execFile);

const SOFFICE_ENV = 'HTML2PPTX_SOFFICE';
const GS_ENV = 'HTML2PPTX_GS';

const SOFFICE_HINT =
  'Install LibreOffice (soffice): macOS `brew install --cask libreoffice`, Linux `apt install libreoffice`';
const GS_HINT = 'Install Ghostscript (gs): macOS `brew install ghostscript`, Linux `apt install ghostscript`';

const SOFFICE_CANDIDATES = [
  'soffice',
  '/Applications/LibreOffice.app/Contents/MacOS/soffice',
  '/usr/bin/soffice',
  '/usr/local/bin/soffice',
];

const GS_CANDIDATES = ['gs', 'gswin64c', '/usr/bin/gs', '/usr/local/bin/gs'];

async function isExecutable(filePath: string): Promise<boolean> {
  try {
    await fs.access(filePath);
    await execFileAsync(filePath, ['--version'], { timeout: 10_000 });
    return true;
  } catch {
    return false;
  }
}

async function resolveFromCandidates(envVar: string, candidates: string[]): Promise<string | null> {
  const override = process.env[envVar];
  if (override) {
    return (await isExecutable(override)) ? override : null;
  }

  for (const candidate of candidates) {
    if (candidate.includes('/')) {
      if (await isExecutable(candidate)) return candidate;
      continue;
    }
    try {
      const { stdout } = await execFileAsync('which', [candidate], { timeout: 5_000 });
      const resolved = stdout.trim().split('\n')[0];
      if (resolved && (await isExecutable(resolved))) return resolved;
    } catch {
      // not on PATH
    }
  }

  return null;
}

async function resolveSoffice(): Promise<string | null> {
  return resolveFromCandidates(SOFFICE_ENV, SOFFICE_CANDIDATES);
}

async function resolveGs(): Promise<string | null> {
  return resolveFromCandidates(GS_ENV, GS_CANDIDATES);
}

/** Whether LibreOffice and Ghostscript are available for PPTX rendering. */
export async function isRendererAvailable(): Promise<boolean> {
  const soffice = await resolveSoffice();
  const gs = await resolveGs();
  return soffice !== null && gs !== null;
}

async function assertRendererAvailable(): Promise<{ soffice: string; gs: string }> {
  const soffice = await resolveSoffice();
  if (!soffice) {
    throw new Error(`LibreOffice (soffice) not found. ${SOFFICE_HINT}`);
  }

  const gs = await resolveGs();
  if (!gs) {
    throw new Error(`Ghostscript (gs) not found. ${GS_HINT}`);
  }

  return { soffice, gs };
}

async function convertPptxToPdf(soffice: string, pptxPath: string, workDir: string): Promise<string> {
  const resolvedPptx = path.resolve(pptxPath);
  await execFileAsync(soffice, ['--headless', '--convert-to', 'pdf', '--outdir', workDir, resolvedPptx], {
    timeout: 120_000,
  });

  const base = path.basename(resolvedPptx, path.extname(resolvedPptx));
  const pdfPath = path.join(workDir, `${base}.pdf`);
  try {
    await fs.access(pdfPath);
  } catch {
    throw new Error(`LibreOffice did not produce expected PDF: ${pdfPath}`);
  }
  return pdfPath;
}

async function convertPdfToPngs(gs: string, pdfPath: string, workDir: string, prefix: string): Promise<string[]> {
  const outPattern = path.join(workDir, `${prefix}-%d.png`);
  await execFileAsync(
    gs,
    ['-dNOPAUSE', '-dBATCH', '-sDEVICE=pngalpha', '-r96', `-sOutputFile=${outPattern}`, pdfPath],
    { timeout: 120_000 },
  );

  const entries = await fs.readdir(workDir);
  const pngs = entries
    .filter((name) => name.startsWith(`${prefix}-`) && name.endsWith('.png'))
    .sort((a, b) => {
      const pageA = parseInt(a.slice(prefix.length + 1, -4), 10);
      const pageB = parseInt(b.slice(prefix.length + 1, -4), 10);
      return pageA - pageB;
    })
    .map((name) => path.join(workDir, name));

  if (pngs.length === 0) {
    throw new Error(`Ghostscript did not produce PNG output in ${workDir}`);
  }

  return pngs;
}

/**
 * Render each slide in a PPTX to PNG via LibreOffice (PDF) + Ghostscript (pngalpha at 96 DPI).
 * Output dimensions are ~1280×720 for 16:9 slides.
 */
export async function renderPptxToPngs(pptxPath: string, outDir: string): Promise<string[]> {
  const { soffice, gs } = await assertRendererAvailable();

  const resolvedOut = path.resolve(outDir);
  await fs.mkdir(resolvedOut, { recursive: true });

  const prefix = path.basename(pptxPath, path.extname(pptxPath));
  const pdfPath = await convertPptxToPdf(soffice, pptxPath, resolvedOut);
  const pngPaths = await convertPdfToPngs(gs, pdfPath, resolvedOut, prefix);

  for (const pngPath of pngPaths) {
    const { width, height } = await readPngDimensions(pngPath);
    if (width !== STAGE_WIDTH_PX || height !== STAGE_HEIGHT_PX) {
      throw new Error(
        `Unexpected PNG dimensions ${width}×${height} for ${pngPath}; expected ${STAGE_WIDTH_PX}×${STAGE_HEIGHT_PX}`,
      );
    }
  }

  return pngPaths;
}

async function readPngDimensions(pngPath: string): Promise<{ width: number; height: number }> {
  const buf = await fs.readFile(pngPath);
  if (buf.length < 24 || buf[0] !== 0x89 || buf[1] !== 0x50) {
    throw new Error(`Invalid PNG file: ${pngPath}`);
  }
  const width = buf.readUInt32BE(16);
  const height = buf.readUInt32BE(20);
  return { width, height };
}
