import fs from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import JSZip from 'jszip';
import { PmlPackage } from 'openxmlsdkts';
import { finalizeContentTypes } from './relationships.js';
import {
  IBM_PLEX_FONT_FACES,
  addFontContentTypesXml,
  addFontRelationshipsXml,
  buildEmbeddedFontListXml,
  collectUsedTypefaces,
  injectEmbeddedFontListXml,
  resolveEmbeddedFonts,
  type EmbeddedFonts,
} from './font-embed.js';

const PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const CONTENT_TYPES_PART = '[Content_Types].xml';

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

/**
 * Drop redundant `[Content_Types].xml` Overrides — those whose ContentType already
 * equals the Default for the part's extension (the lib adds a per-image png Override
 * even though a png Default covers it). Real PowerPoint / python-pptx emit none of
 * these; the redundant per-media Overrides are the only content-types difference
 * from a canonical package.
 */
export function canonicalizeContentTypesXml(xml: string): string {
  const defaults = new Map<string, string>();
  for (const tag of xml.match(/<Default\b[^>]*\/?>/g) ?? []) {
    const ext = tag.match(/Extension=["']([^"']+)["']/)?.[1];
    const ct = tag.match(/ContentType=["']([^"']+)["']/)?.[1];
    if (ext && ct) defaults.set(ext.toLowerCase(), ct);
  }
  return xml.replace(/<Override\b[^>]*\/?>/g, (tag) => {
    const part = tag.match(/PartName=["']([^"']+)["']/)?.[1];
    const ct = tag.match(/ContentType=["']([^"']+)["']/)?.[1];
    if (!part || !ct) return tag;
    const ext = part.split('.').pop()?.toLowerCase() ?? '';
    return defaults.get(ext) === ct ? '' : tag;
  });
}

/**
 * Repair a slideMaster's layout relationships so each `slideLayoutN.xml` part is
 * referenced exactly once. The vendored seed (generated via python-pptx) ships a
 * master whose rels reference one layout twice and leave another orphaned (e.g.
 * `rId7 → slideLayout1` while `slideLayout7.xml` is unreferenced) — a duplicate
 * reference + orphaned part that makes PowerPoint prompt to repair (its repair
 * fixes exactly this). Repoint each duplicate reference to an orphaned layout,
 * preserving rIds so the slideMaster's `sldLayoutIdLst` stays valid.
 */
export function repairLayoutRels(xml: string, layoutParts: Set<string>): string {
  const referenced = [...xml.matchAll(/Target="\.\.\/slideLayouts\/(slideLayout\d+\.xml)"/g)].map((m) => m[1]);
  const orphans = [...layoutParts]
    .filter((l) => !referenced.includes(l))
    .sort((a, b) => parseInt(a.match(/\d+/)![0], 10) - parseInt(b.match(/\d+/)![0], 10));
  if (orphans.length === 0) return xml;

  const seen = new Set<string>();
  let oi = 0;
  return xml.replace(/(Target=")\.\.\/slideLayouts\/(slideLayout\d+\.xml)(")/g, (full, pre, layout, post) => {
    if (!seen.has(layout)) {
      seen.add(layout);
      return full;
    }
    if (oi < orphans.length) return `${pre}../slideLayouts/${orphans[oi++]}${post}`;
    return full;
  });
}

const PRESENTATION_PART = 'ppt/presentation.xml';
const PRESENTATION_RELS_PART = 'ppt/_rels/presentation.xml.rels';
const SLIDE_PART_RE = /^ppt\/slides\/slide\d+\.xml$/;
const RID_NUM_RE = /Id="rId(\d+)"|Id='rId(\d+)'/g;

/**
 * Decide whether to embed the deck fonts and, if so, resolve which TTFs to write.
 *
 * Embedding is gated to real multi-slide decks: single-slide packages are the
 * per-layer raster throwaways (and the minimal-deck test fixture), where embedding
 * ~600 KB per slide would only bloat transient artifacts. For a real deck we scan
 * the slide XML for the typefaces actually used and embed the registered IBM Plex
 * faces that match — sourcing TTF bytes from the fixture font directory. Relationship
 * ids are allocated above the current max in presentation.xml.rels.
 */
async function computeEmbeddedFonts(src: JSZip): Promise<EmbeddedFonts | undefined> {
  const slideNames = Object.keys(src.files).filter((n) => SLIDE_PART_RE.test(n));
  if (slideNames.length < 2) return undefined;

  const relsFile = src.files[PRESENTATION_RELS_PART];
  const presFile = src.files[PRESENTATION_PART];
  if (!relsFile || !presFile) return undefined;

  const slideXmls = await Promise.all(slideNames.map((n) => src.files[n].async('string')));
  const usedTypefaces = collectUsedTypefaces(slideXmls);
  if (usedTypefaces.size === 0) return undefined;

  const relsXml = await relsFile.async('string');
  let maxRid = 0;
  for (const m of relsXml.matchAll(RID_NUM_RE)) {
    maxRid = Math.max(maxRid, parseInt(m[1] ?? m[2] ?? '0', 10));
  }

  return resolveEmbeddedFonts(usedTypefaces, IBM_PLEX_FONT_FACES, maxRid + 1);
}

/**
 * Re-emit a saved package buffer as a clean OPC zip:
 *  - drop ZIP directory entries (names ending in `/`). OPC part names never end
 *    in `/`; jszip writes folder entries that PowerPoint's strict reader repairs
 *    over (LibreOffice, python-pptx, the XSD/OpenXml validators all ignore them).
 *  - canonicalize every `*.rels` root (see canonicalizeRelsXml).
 *  - embed the deck TTFs (see font-embed.ts) so renderers reproduce Chrome's glyph
 *    metrics; the `.fntdata` parts, presentation `embeddedFontLst`, font rels, and
 *    content-type Overrides are all added here so the package stays schema-valid.
 *  - emit `[Content_Types].xml` first, as PowerPoint expects.
 */
async function canonicalizePackage(buffer: Buffer): Promise<Buffer> {
  const src = await JSZip.loadAsync(buffer);
  const fileNames = Object.keys(src.files)
    .filter((name) => !src.files[name].dir)
    .sort((a, b) => {
      if (a === CONTENT_TYPES_PART) return -1;
      if (b === CONTENT_TYPES_PART) return 1;
      return a < b ? -1 : a > b ? 1 : 0;
    });

  const layoutParts = new Set(
    fileNames
      .filter((n) => /^ppt\/slideLayouts\/slideLayout\d+\.xml$/.test(n))
      .map((n) => path.posix.basename(n)),
  );

  const embedded = await computeEmbeddedFonts(src);
  const fontListXml = embedded ? buildEmbeddedFontListXml(embedded.fonts) : '';

  const out = new JSZip();
  for (const name of fileNames) {
    if (name === CONTENT_TYPES_PART) {
      let ct = canonicalizeContentTypesXml(await src.files[name].async('string'));
      if (embedded) ct = addFontContentTypesXml(ct, embedded);
      out.file(name, ct);
    } else if (embedded && name === PRESENTATION_PART) {
      out.file(name, injectEmbeddedFontListXml(await src.files[name].async('string'), fontListXml));
    } else if (embedded && name === PRESENTATION_RELS_PART) {
      out.file(name, addFontRelationshipsXml(canonicalizeRelsXml(await src.files[name].async('string')), embedded));
    } else if (/^ppt\/slideMasters\/_rels\/slideMaster\d+\.xml\.rels$/.test(name)) {
      out.file(name, repairLayoutRels(canonicalizeRelsXml(await src.files[name].async('string')), layoutParts));
    } else if (name.endsWith('.rels')) {
      out.file(name, canonicalizeRelsXml(await src.files[name].async('string')));
    } else {
      out.file(name, await src.files[name].async('nodebuffer'));
    }
  }

  if (embedded) {
    for (const part of embedded.parts) {
      out.file(part.partName, part.data);
    }
  }
  // jszip implicitly creates folder entries for nested paths (e.g. `ppt/media/`).
  // OPC packages must not contain directory entries, so strip them before emit.
  for (const name of Object.keys(out.files)) {
    if (out.files[name].dir) delete out.files[name];
  }
  return out.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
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
  const canonical = await canonicalizePackage(buffer);
  await fs.writeFile(outputPath, canonical);
}
