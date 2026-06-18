import { execFile } from 'node:child_process';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { promisify } from 'node:util';
import { STAGE_HEIGHT_PX, STAGE_WIDTH_PX } from '../coords.js';
import { getLogger } from '../logging/logger.js';
import { defaultTemplatePath } from '../pptx/template.js';
import { managedExecFile } from '../subprocess/managed.js';

const execFileAsync = promisify(execFile);

const SOFFICE_ENV = 'HTML2PPTX_SOFFICE';
const GS_ENV = 'HTML2PPTX_GS';

// Per-process LibreOffice user profile. soffice serialises on a single shared
// profile lock by default, so concurrent convert/diff processes collide ("did
// not produce expected PDF"). A profile keyed by PID isolates parallel processes
// while staying warm within one process. Override with HTML2PPTX_SOFFICE_PROFILE.
const SOFFICE_PROFILE_URI = (() => {
  const dir = process.env.HTML2PPTX_SOFFICE_PROFILE
    ?? path.join(os.tmpdir(), `html2pptx-soffice-${process.pid}`);
  return `file://${path.resolve(dir)}`;
})();

const SOFFICE_HINT =
  'Install LibreOffice (soffice): macOS `brew install --cask libreoffice`, Linux `apt install libreoffice`';
const GS_HINT = 'Install Ghostscript (gs): macOS `brew install ghostscript`, Linux `apt install ghostscript`';

const SOFFICE_CANDIDATES = [
  'soffice',
  '/Applications/LibreOffice.app/Contents/MacOS/soffice',
  '/usr/bin/soffice',
  '/usr/local/bin/soffice',
];

const GS_CANDIDATES = [
  'gs',
  'gswin64c',
  '/opt/homebrew/bin/gs',
  '/usr/local/bin/gs',
  '/usr/bin/gs',
];

const ALLOWED_OVERRIDE_PATHS = new Set([...SOFFICE_CANDIDATES, ...GS_CANDIDATES]);

type ExecutableStatus = 'ok' | 'missing' | 'failed';

function isEnoent(err: unknown): boolean {
  return (err as NodeJS.ErrnoException).code === 'ENOENT';
}

async function checkExecutable(filePath: string): Promise<ExecutableStatus> {
  try {
    await fs.access(filePath);
  } catch (err) {
    return isEnoent(err) ? 'missing' : 'failed';
  }

  try {
    await execFileAsync(filePath, ['--version'], { timeout: 10_000 });
    return 'ok';
  } catch (err) {
    return isEnoent(err) ? 'missing' : 'failed';
  }
}

function isAllowedOverride(filePath: string): boolean {
  if (ALLOWED_OVERRIDE_PATHS.has(filePath)) return true;
  // Allow overrides that match a known candidate basename on an absolute path
  const base = path.basename(filePath);
  return [...SOFFICE_CANDIDATES, ...GS_CANDIDATES].some(
    (c) => !c.includes('/') && c === base,
  );
}

async function resolveFromCandidates(
  envVar: string,
  candidates: string[],
  toolName: string,
): Promise<string | null> {
  const override = process.env[envVar];
  if (override) {
    if (!isAllowedOverride(override)) {
      throw new Error(
        `${envVar}="${override}" is not an allowed ${toolName} path. Use a standard install location or PATH name.`,
      );
    }
    const status = await checkExecutable(override);
    if (status === 'ok') return override;
    if (status === 'missing') return null;
    throw new Error(`${toolName} at ${override} (from ${envVar}) failed --version check`);
  }

  for (const candidate of candidates) {
    if (candidate.includes('/')) {
      if ((await checkExecutable(candidate)) === 'ok') return candidate;
      continue;
    }
    try {
      const lookupCmd = process.platform === 'win32' ? 'where' : 'which';
      const { stdout } = await execFileAsync(lookupCmd, [candidate], { timeout: 5_000 });
      const resolved = stdout.trim().split('\n')[0];
      if (resolved && (await checkExecutable(resolved)) === 'ok') return resolved;
    } catch (err) {
      if (!isEnoent(err)) {
        getLogger().child({ component: 'pptx-to-png', candidate }).debug(
          { err: (err as Error).message },
          'which lookup failed',
        );
      }
    }
  }

  return null;
}

let sofficePromise: Promise<string | null> | undefined;
let gsPromise: Promise<string | null> | undefined;

async function resolveSoffice(): Promise<string | null> {
  return (sofficePromise ??= resolveFromCandidates(SOFFICE_ENV, SOFFICE_CANDIDATES, 'LibreOffice (soffice)'));
}

async function resolveGs(): Promise<string | null> {
  return (gsPromise ??= resolveFromCandidates(GS_ENV, GS_CANDIDATES, 'Ghostscript (gs)'));
}

let rendererAvailablePromise: Promise<boolean> | undefined;

/** Whether LibreOffice and Ghostscript are available for PPTX rendering (memoized per process). */
export function isRendererAvailable(): Promise<boolean> {
  return (rendererAvailablePromise ??= checkRendererAvailable());
}

async function checkRendererAvailable(): Promise<boolean> {
  const soffice = await resolveSoffice();
  const gs = await resolveGs();
  if (soffice === null || gs === null) return false;

  const workDir = await fs.mkdtemp(path.join(os.tmpdir(), 'html2pptx-render-check-'));
  try {
    const pdfPath = await convertPptxToPdf(soffice, defaultTemplatePath(), workDir);
    await convertPdfToPngs(gs, pdfPath, workDir, 'renderer-check');
    return true;
  } catch {
    return false;
  } finally {
    await fs.rm(workDir, { recursive: true, force: true }).catch(() => undefined);
  }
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

export interface RenderPptxOptions {
  signal?: AbortSignal;
}

async function convertPptxToPdf(
  soffice: string,
  pptxPath: string,
  workDir: string,
  options: RenderPptxOptions = {},
): Promise<string> {
  const resolvedPptx = path.resolve(pptxPath);
  try {
    await managedExecFile(
      soffice,
      [
        `-env:UserInstallation=${SOFFICE_PROFILE_URI}`,
        '--headless', '--norestore', '--convert-to', 'pdf', '--outdir', workDir, resolvedPptx,
      ],
      { timeoutMs: 120_000, signal: options.signal },
    );
  } catch (err) {
    const detail = err instanceof Error ? err.message : String(err);
    throw new Error(
      `LibreOffice failed converting ${resolvedPptx} to PDF (${soffice}): ${detail}. ${SOFFICE_HINT}`,
    );
  }

  const base = path.basename(resolvedPptx, path.extname(resolvedPptx));
  const pdfPath = path.join(workDir, `${base}.pdf`);
  try {
    await fs.access(pdfPath);
  } catch {
    throw new Error(`LibreOffice did not produce expected PDF: ${pdfPath}`);
  }
  return pdfPath;
}

async function convertPdfToPngs(
  gs: string,
  pdfPath: string,
  workDir: string,
  prefix: string,
  options: RenderPptxOptions = {},
): Promise<string[]> {
  const outPattern = path.join(workDir, `${prefix}-%d.png`);
  try {
    await managedExecFile(
      gs,
      ['-dNOPAUSE', '-dBATCH', '-sDEVICE=pngalpha', '-r96', `-sOutputFile=${outPattern}`, pdfPath],
      { timeoutMs: 120_000, signal: options.signal },
    );
  } catch (err) {
    const detail = err instanceof Error ? err.message : String(err);
    throw new Error(
      `Ghostscript failed rendering ${pdfPath} to PNG (${gs}): ${detail}. ${GS_HINT}`,
    );
  }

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
export async function renderPptxToPngs(
  pptxPath: string,
  outDir: string,
  options: RenderPptxOptions = {},
): Promise<string[]> {
  const { soffice, gs } = await assertRendererAvailable();

  const resolvedOut = path.resolve(outDir);
  await fs.mkdir(resolvedOut, { recursive: true });

  const prefix = path.basename(pptxPath, path.extname(pptxPath));
  const pdfPath = await convertPptxToPdf(soffice, pptxPath, resolvedOut, options);
  const pngPaths = await convertPdfToPngs(gs, pdfPath, resolvedOut, prefix, options);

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
