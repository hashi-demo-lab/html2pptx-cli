import fs from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { PmlPackage } from 'openxmlsdkts';
import { finalizeContentTypes } from './relationships.js';

const MODULE_DIR = path.dirname(fileURLToPath(import.meta.url));

/** Default blank 16:9 template shipped with the package. */
export function defaultTemplatePath(): string {
  return path.resolve(MODULE_DIR, '../../templates/blank-16x9.pptx');
}

/** Open a template PPTX via PmlPackage.open. */
export async function openTemplate(templatePath?: string): Promise<PmlPackage> {
  const resolved = path.resolve(templatePath ?? defaultTemplatePath());
  let buffer: Buffer;
  try {
    buffer = await fs.readFile(resolved);
  } catch (err) {
    const code = (err as NodeJS.ErrnoException).code;
    if (code === 'ENOENT') {
      throw new Error(`Template PPTX not found: ${resolved}`);
    }
    throw new Error(`Failed to read template PPTX (${resolved}): ${(err as Error).message}`);
  }

  return PmlPackage.open(new Blob([new Uint8Array(buffer)]));
}

let cachedDefaultTemplateBytes: Promise<Buffer> | undefined;

async function readDefaultTemplateBytes(): Promise<Buffer> {
  const resolved = defaultTemplatePath();
  try {
    return await fs.readFile(resolved);
  } catch (err) {
    const code = (err as NodeJS.ErrnoException).code;
    if (code === 'ENOENT') {
      throw new Error(`Template PPTX not found: ${resolved}`);
    }
    throw new Error(`Failed to read template PPTX (${resolved}): ${(err as Error).message}`);
  }
}

/**
 * Open the default blank template from a process-cached byte buffer.
 * Avoids re-reading the template file on every call (e.g. per-layer throwaway slides);
 * each call still returns an independent PmlPackage.
 */
export async function openDefaultTemplateCached(): Promise<PmlPackage> {
  cachedDefaultTemplateBytes ??= readDefaultTemplateBytes();
  const buffer = await cachedDefaultTemplateBytes;
  return PmlPackage.open(new Blob([new Uint8Array(buffer)]));
}

/** Write a PmlPackage to disk as a .pptx file. */
export async function writePackage(pkg: PmlPackage, outputPath: string): Promise<void> {
  finalizeContentTypes(pkg);
  const blob = await pkg.saveToBlobAsync();
  const buffer = Buffer.from(await blob.arrayBuffer());
  await fs.writeFile(outputPath, buffer);
}
