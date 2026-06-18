import fs from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import JSZip from 'jszip';
import { PmlPackage } from 'openxmlsdkts';
import { finalizeContentTypes } from './relationships.js';

const PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';

/**
 * Canonicalize an OPC relationships part. openxmlsdkts serializes lib-created
 * rels with a generated prefix on the root (`<p0:Relationships xmlns=… xmlns:p0=…>`)
 * and no XML declaration. That is valid XML — and the Microsoft OpenXmlValidator
 * passes it — but PowerPoint parses the raw .rels markup and prompts to repair.
 * Rewrite to the default-namespace form PowerPoint emits itself.
 */
export function canonicalizeRelsXml(xml: string): string {
  let out = xml
    .replace(/<([A-Za-z0-9]+):Relationships\b[^>]*>/, `<Relationships xmlns="${PKG_REL_NS}">`)
    .replace(/<\/[A-Za-z0-9]+:Relationships>/, '</Relationships>')
    .replace(/<([A-Za-z0-9]+):Relationship\b/g, '<Relationship');
  if (!/^\s*<\?xml/.test(out)) {
    out = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n${out}`;
  }
  return out;
}

/** Rewrite every `*.rels` entry in a saved package buffer to canonical form. */
async function canonicalizePackageRels(buffer: Buffer): Promise<Buffer> {
  const zip = await JSZip.loadAsync(buffer);
  const relsEntries = Object.keys(zip.files).filter((name) => name.endsWith('.rels'));
  let changed = false;
  for (const name of relsEntries) {
    const original = await zip.files[name].async('string');
    const canonical = canonicalizeRelsXml(original);
    if (canonical !== original) {
      zip.file(name, canonical);
      changed = true;
    }
  }
  if (!changed) return buffer;
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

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
  const canonical = await canonicalizePackageRels(buffer);
  await fs.writeFile(outputPath, canonical);
}
