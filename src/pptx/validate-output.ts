import { validateFile } from '@xarsh/ooxml-validator';
import { execFile } from 'node:child_process';
import fs from 'node:fs/promises';
import path from 'node:path';
import { promisify } from 'node:util';
import { PmlPackage, XDocument, type XElement } from 'openxmlsdkts';
import { resolveRelationshipTarget } from './relationships.js';

const execFileAsync = promisify(execFile);

const CONTENT_TYPES_PART = '[Content_Types].xml';
const OFFICE_REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const RELATIONSHIP_CONTENT_TYPE = 'application/vnd.openxmlformats-package.relationships+xml';
const PRESENTATION_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml';
const SLIDE_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml';

const REQUIRED_PARTS = [
  CONTENT_TYPES_PART,
  '_rels/.rels',
  'ppt/presentation.xml',
] as const;

const REQUIRED_DEFAULT_CONTENT_TYPES = new Map([
  ['rels', RELATIONSHIP_CONTENT_TYPE],
  ['xml', 'application/xml'],
]);

const REQUIRED_OVERRIDE_CONTENT_TYPES = new Map([
  ['/ppt/presentation.xml', PRESENTATION_CONTENT_TYPE],
]);

const INVALID_ATTR_MARKER = 'NoNamespace=';

export interface ValidatePptxOptions {
  /** When true, run OOXML XSD schema validation via @xarsh/ooxml-validator. Default: true. */
  xsdValidation?: boolean;
  /** When true, run LibreOffice headless PDF export if soffice is available. */
  libreOfficeSmokeTest?: boolean;
}

export interface ValidatePptxResult {
  ok: boolean;
  message?: string;
}

interface RelationshipRef {
  id: string;
  type: string;
  target: string;
  targetMode?: string;
}

async function verifyZipIntegrity(filePath: string): Promise<ValidatePptxResult> {
  try {
    await execFileAsync('unzip', ['-t', filePath], { timeout: 120_000 });
    return { ok: true };
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    if ((err as NodeJS.ErrnoException).code === 'ENOENT') {
      return { ok: false, message: 'unzip not found (required for PPTX zip integrity check)' };
    }
    return { ok: false, message: `zip integrity check failed: ${message}` };
  }
}

async function listPackageEntries(filePath: string): Promise<string[]> {
  const { stdout } = await execFileAsync('unzip', ['-Z1', filePath], { timeout: 60_000 });
  return stdout.split('\n').filter(Boolean);
}

function zipEntryPattern(entry: string): string {
  return entry.replace(/[\\[\]*?]/g, (char) => `\\${char}`);
}

async function readPackagePart(filePath: string, entry: string): Promise<string> {
  const { stdout } = await execFileAsync('unzip', ['-p', filePath, zipEntryPattern(entry)], {
    maxBuffer: 64 * 1024 * 1024,
    timeout: 60_000,
  });
  return stdout;
}

function attributeValue(element: XElement, localName: string, namespaceName?: string): string | undefined {
  const attr = element
    .attributes()
    .find(
      (candidate) =>
        candidate.name.localName === localName &&
        (namespaceName === undefined || candidate.name.namespaceName === namespaceName),
    );
  return attr?.value;
}

function childrenByLocalName(element: XElement, localName: string): XElement[] {
  return element.elements().filter((child) => child.name.localName === localName);
}

function packageExtension(entry: string): string {
  const baseName = path.posix.basename(entry);
  if (baseName.startsWith('.') && !baseName.slice(1).includes('.')) {
    return baseName.slice(1);
  }
  return path.posix.extname(entry).slice(1);
}

function parseXmlPart(content: string, entry: string): XDocument {
  try {
    return XDocument.parse(content);
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    throw new Error(`failed to parse ${entry}: ${message}`);
  }
}

function verifyRequiredParts(entries: Set<string>): ValidatePptxResult {
  const missing = REQUIRED_PARTS.filter((part) => !entries.has(part));
  if (missing.length > 0) {
    return { ok: false, message: `missing required OPC parts: ${missing.join(', ')}` };
  }
  return { ok: true };
}

/**
 * Reject ZIP directory entries (names ending in `/`). OPC part names never end in
 * `/`, so a conformant package contains only file entries. Some zip writers (jszip)
 * add folder entries; the XSD/OpenXml validators, LibreOffice and python-pptx all
 * ignore them, but PowerPoint's strict OPC reader prompts to repair.
 */
function verifyNoDirectoryEntries(entries: Set<string>): ValidatePptxResult {
  const dirs = [...entries].filter((entry) => entry.endsWith('/'));
  if (dirs.length > 0) {
    const preview = dirs.slice(0, 5).join(', ');
    const suffix = dirs.length > 5 ? ` (+${dirs.length - 5} more)` : '';
    return {
      ok: false,
      message: `package contains ${dirs.length} ZIP directory entr${dirs.length === 1 ? 'y' : 'ies'} — PowerPoint prompts to repair: ${preview}${suffix}`,
    };
  }
  return { ok: true };
}

async function verifyContentTypes(filePath: string, entries: Set<string>): Promise<ValidatePptxResult> {
  try {
    const doc = parseXmlPart(await readPackagePart(filePath, CONTENT_TYPES_PART), CONTENT_TYPES_PART);
    const root = doc.root;
    if (!root) {
      return { ok: false, message: `${CONTENT_TYPES_PART} has no document root` };
    }

    const defaults = new Map<string, string>();
    const overrides = new Map<string, string>();
    for (const child of root.elements()) {
      if (child.name.localName === 'Default') {
        const extension = attributeValue(child, 'Extension');
        const contentType = attributeValue(child, 'ContentType');
        if (extension && contentType) defaults.set(extension, contentType);
      } else if (child.name.localName === 'Override') {
        const partName = attributeValue(child, 'PartName');
        const contentType = attributeValue(child, 'ContentType');
        if (partName && overrides.has(partName)) {
          return { ok: false, message: `duplicate content type Override for ${partName}` };
        }
        if (partName && contentType) overrides.set(partName, contentType);
      }
    }

    for (const [extension, expected] of REQUIRED_DEFAULT_CONTENT_TYPES) {
      if (defaults.get(extension) !== expected) {
        return {
          ok: false,
          message: `missing required content type Default for .${extension}`,
        };
      }
    }

    for (const [partName, expected] of REQUIRED_OVERRIDE_CONTENT_TYPES) {
      if (overrides.get(partName) !== expected) {
        return {
          ok: false,
          message: `missing required content type Override for ${partName}`,
        };
      }
    }

    const missingCoverage: string[] = [];
    const missingOverrides: string[] = [];
    for (const entry of entries) {
      if (entry.endsWith('/') || entry === CONTENT_TYPES_PART) continue;

      const partName = `/${entry}`;
      const extension = packageExtension(entry);
      const hasOverride = overrides.has(partName);
      const hasDefault = extension.length > 0 && defaults.has(extension);
      if (!hasOverride && !hasDefault) {
        missingCoverage.push(entry);
      }
      if (entry.endsWith('.xml') && !hasOverride) {
        missingOverrides.push(partName);
      }
    }

    if (missingCoverage.length > 0) {
      return {
        ok: false,
        message: `missing content type coverage for: ${missingCoverage.join(', ')}`,
      };
    }
    if (missingOverrides.length > 0) {
      return {
        ok: false,
        message: `missing content type Override for XML parts: ${missingOverrides.join(', ')}`,
      };
    }

    const badSlideOverrides = [...entries]
      .filter((entry) => /^ppt\/slides\/slide\d+\.xml$/.test(entry))
      .filter((entry) => overrides.get(`/${entry}`) !== SLIDE_CONTENT_TYPE);
    if (badSlideOverrides.length > 0) {
      return {
        ok: false,
        message: `missing slide content type Override for: ${badSlideOverrides.join(', ')}`,
      };
    }

    return { ok: true };
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    return { ok: false, message: `content type validation failed: ${message}` };
  }
}

async function scanForInvalidAttributes(filePath: string, entries: Set<string>): Promise<ValidatePptxResult> {
  try {
    const xmlParts = [...entries]
      .map((line) => line.trim())
      .filter((line) => line.length > 0 && (line.endsWith('.xml') || line.endsWith('.rels')))
      .filter((line) => line !== CONTENT_TYPES_PART);

    for (const part of xmlParts) {
      const content = await readPackagePart(filePath, part);
      if (content.includes(INVALID_ATTR_MARKER)) {
        return {
          ok: false,
          message: `invalid XML attribute serialization in ${part} (${INVALID_ATTR_MARKER})`,
        };
      }
    }
    return { ok: true };
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    return { ok: false, message: `failed to scan package XML: ${message}` };
  }
}

/**
 * Detect non-canonical namespace serialization: a content XML part declaring the
 * same namespace URI under two or more prefixes. This is the signature of the
 * generated-prefix explosion (xmlns:p0…xmlns:p119 on one slide) — valid XML that
 * the XSD validator (and the Microsoft OpenXmlValidator, which reads the package
 * model) accept, but which makes PowerPoint prompt to repair. Also covers .rels
 * parts: a prefixed `<p0:Relationships>` root declares the package namespace
 * twice (default + p0) and is the same class of repair trigger.
 */
async function verifyNamespaceHygiene(filePath: string, entries: Set<string>): Promise<ValidatePptxResult> {
  try {
    const xmlParts = [...entries]
      .map((line) => line.trim())
      .filter((line) => (line.endsWith('.xml') || line.endsWith('.rels')) && line !== CONTENT_TYPES_PART);

    const declRe = /xmlns(?::([A-Za-z0-9_]+))?=["']([^"']+)["']/g;
    for (const part of xmlParts) {
      const content = await readPackagePart(filePath, part);
      const uriToPrefixes = new Map<string, Set<string>>();
      for (const match of content.matchAll(declRe)) {
        const prefix = match[1] ?? '(default)';
        const uri = match[2];
        const set = uriToPrefixes.get(uri) ?? new Set<string>();
        set.add(prefix);
        uriToPrefixes.set(uri, set);
      }
      for (const [uri, prefixes] of uriToPrefixes) {
        if (prefixes.size >= 2) {
          return {
            ok: false,
            message:
              `non-canonical namespace serialization in ${part}: ${uri} declared under ` +
              `${prefixes.size} prefixes — PowerPoint will prompt to repair. ` +
              'Declare canonical p/a/r prefixes once at the part root.',
          };
        }
      }
    }
    return { ok: true };
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    return { ok: false, message: `namespace hygiene scan failed: ${message}` };
  }
}

function relationshipSourceUri(relsEntry: string): string {
  if (relsEntry === '_rels/.rels') {
    return '/';
  }

  const marker = '/_rels/';
  const markerIndex = relsEntry.lastIndexOf(marker);
  if (markerIndex < 0 || !relsEntry.endsWith('.rels')) {
    throw new Error(`invalid relationship part path: ${relsEntry}`);
  }

  const sourceDir = relsEntry.slice(0, markerIndex);
  const sourceName = relsEntry.slice(markerIndex + marker.length, -'.rels'.length);
  return `/${sourceDir}/${sourceName}`;
}

function parseRelationships(content: string, relsEntry: string): RelationshipRef[] {
  const doc = parseXmlPart(content, relsEntry);
  const root = doc.root;
  if (!root) return [];
  return childrenByLocalName(root, 'Relationship').map((rel) => ({
    id: attributeValue(rel, 'Id') ?? '',
    type: attributeValue(rel, 'Type') ?? '',
    target: attributeValue(rel, 'Target') ?? '',
    targetMode: attributeValue(rel, 'TargetMode'),
  }));
}

function isExternalRelationship(rel: RelationshipRef): boolean {
  return (
    rel.targetMode?.toLowerCase() === 'external' ||
    /^[a-z][a-z0-9+.-]*:/i.test(rel.target)
  );
}

async function verifyRelationshipTargets(filePath: string, entries: Set<string>): Promise<ValidatePptxResult> {
  try {
    const fileEntries = new Set([...entries].filter((entry) => !entry.endsWith('/')));
    const relEntries = [...entries].filter((entry) => entry.endsWith('.rels'));

    for (const relsEntry of relEntries) {
      const rels = parseRelationships(await readPackagePart(filePath, relsEntry), relsEntry);
      const ids = new Set<string>();
      for (const rel of rels) {
        if (!rel.id) {
          return { ok: false, message: `relationship in ${relsEntry} is missing Id` };
        }
        if (ids.has(rel.id)) {
          return { ok: false, message: `duplicate relationship Id ${rel.id} in ${relsEntry}` };
        }
        ids.add(rel.id);

        if (!rel.target) {
          return { ok: false, message: `relationship ${rel.id} in ${relsEntry} is missing Target` };
        }
        if (isExternalRelationship(rel)) continue;

        const targetWithoutFragment = rel.target.split('#', 1)[0];
        if (!targetWithoutFragment) continue;

        const resolved = resolveRelationshipTarget(relationshipSourceUri(relsEntry), targetWithoutFragment);
        const entry = resolved.slice(1);
        if (!fileEntries.has(entry)) {
          return {
            ok: false,
            message: `relationship target does not exist: ${relsEntry} ${rel.id} -> ${rel.target} (${resolved})`,
          };
        }
      }
    }

    return { ok: true };
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    return { ok: false, message: `relationship validation failed: ${message}` };
  }
}

async function verifyPresentationSlideIds(filePath: string): Promise<ValidatePptxResult> {
  try {
    const presDoc = parseXmlPart(await readPackagePart(filePath, 'ppt/presentation.xml'), 'ppt/presentation.xml');
    const slideIds = presDoc.root?.descendants().filter((el) => el.name.localName === 'sldId') ?? [];

    if (slideIds.length === 0) {
      return { ok: false, message: 'presentation has no p:sldId entries' };
    }

    const numericIds = new Set<string>();
    const relationshipIds = new Set<string>();
    const rels = parseRelationships(
      await readPackagePart(filePath, 'ppt/_rels/presentation.xml.rels'),
      'ppt/_rels/presentation.xml.rels',
    );
    const presentationRels = new Map(rels.map((rel) => [rel.id, rel]));

    for (const slideId of slideIds) {
      const id = attributeValue(slideId, 'id', '');
      const relationshipId = attributeValue(slideId, 'id', OFFICE_REL_NS);
      if (!id || !relationshipId) {
        return { ok: false, message: 'presentation slide entry missing id or r:id' };
      }
      if (numericIds.has(id)) {
        return { ok: false, message: `duplicate presentation slide id ${id}` };
      }
      if (relationshipIds.has(relationshipId)) {
        return { ok: false, message: `duplicate presentation slide r:id ${relationshipId}` };
      }
      numericIds.add(id);
      relationshipIds.add(relationshipId);

      const rel = presentationRels.get(relationshipId);
      if (!rel) {
        return { ok: false, message: `presentation slide r:id has no relationship: ${relationshipId}` };
      }
      if (!rel.type.endsWith('/slide')) {
        return { ok: false, message: `presentation slide r:id does not target a slide: ${relationshipId}` };
      }
    }

    return { ok: true };
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    return { ok: false, message: `presentation validation failed: ${message}` };
  }
}

async function reopenWithOpenXml(filePath: string): Promise<ValidatePptxResult> {
  try {
    const buffer = await fs.readFile(filePath);
    const pkg = await PmlPackage.open(new Blob([buffer]));
    const presentation = await pkg.presentationPart();
    if (!presentation) {
      return { ok: false, message: 'package missing presentation part after reopen' };
    }
    const slides = await presentation.slideParts();
    if (slides.length === 0) {
      return { ok: false, message: 'presentation has no slides after reopen' };
    }
    return { ok: true };
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    return { ok: false, message: `OpenXmlSdkTs reopen failed: ${message}` };
  }
}

async function resolveSoffice(): Promise<string | null> {
  const candidates = [
    process.env.HTML2PPTX_SOFFICE,
    'soffice',
    '/Applications/LibreOffice.app/Contents/MacOS/soffice',
    '/usr/bin/soffice',
  ].filter(Boolean) as string[];

  for (const candidate of candidates) {
    try {
      await execFileAsync(candidate, ['--version'], { timeout: 10_000 });
      return candidate;
    } catch {
      // try next
    }
  }
  return null;
}

function formatXsdErrors(errors: Array<{ description?: string; path?: string }>): string {
  const preview = errors.slice(0, 3).map((error) => {
    const where = error.path ? ` (${error.path})` : '';
    return `${error.description ?? 'unknown schema error'}${where}`;
  });
  const suffix = errors.length > 3 ? `; and ${errors.length - 3} more` : '';
  return `OOXML schema validation failed: ${preview.join('; ')}${suffix}`;
}

async function verifyXsdSchema(filePath: string): Promise<ValidatePptxResult> {
  try {
    const result = await validateFile(filePath);
    if (result.ok) return { ok: true };
    return { ok: false, message: formatXsdErrors(result.errors) };
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    return { ok: false, message: `OOXML schema validation unavailable: ${message}` };
  }
}

async function libreOfficeSmokeTest(filePath: string): Promise<ValidatePptxResult> {
  const soffice = await resolveSoffice();
  if (!soffice) {
    return { ok: true };
  }

  const outDir = await fs.mkdtemp(path.join(path.dirname(filePath), '.html2pptx-validate-'));
  try {
    await execFileAsync(
      soffice,
      ['--headless', '--norestore', '--convert-to', 'pdf', '--outdir', outDir, filePath],
      { timeout: 180_000 },
    );
    const pdfName = `${path.basename(filePath, path.extname(filePath))}.pdf`;
    const pdfPath = path.join(outDir, pdfName);
    try {
      await fs.access(pdfPath);
      return { ok: true };
    } catch {
      return { ok: false, message: 'LibreOffice conversion produced no PDF output' };
    }
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    return { ok: false, message: `LibreOffice smoke test failed: ${message}` };
  } finally {
    await fs.rm(outDir, { recursive: true, force: true }).catch(() => undefined);
  }
}

/** Verify a written PPTX is structurally valid and can be reopened. */
export async function validatePptxOutput(
  filePath: string,
  options: ValidatePptxOptions = {},
): Promise<ValidatePptxResult> {
  try {
    await fs.access(filePath);
  } catch {
    return { ok: false, message: `output file not found: ${filePath}` };
  }

  const zip = await verifyZipIntegrity(filePath);
  if (!zip.ok) return zip;

  let entries: Set<string>;
  try {
    entries = new Set(await listPackageEntries(filePath));
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    return { ok: false, message: `failed to list package parts: ${message}` };
  }

  const xsdValidation = options.xsdValidation !== false;

  const checks: Array<() => Promise<ValidatePptxResult> | ValidatePptxResult> = [
    () => verifyRequiredParts(entries),
    () => verifyNoDirectoryEntries(entries),
    () => verifyContentTypes(filePath, entries),
    () => scanForInvalidAttributes(filePath, entries),
    () => verifyNamespaceHygiene(filePath, entries),
    () => verifyRelationshipTargets(filePath, entries),
    () => verifyPresentationSlideIds(filePath),
    () => reopenWithOpenXml(filePath),
  ];

  if (xsdValidation) {
    checks.push(() => verifyXsdSchema(filePath));
  }

  if (options.libreOfficeSmokeTest) {
    checks.push(() => libreOfficeSmokeTest(filePath));
  }

  for (const check of checks) {
    const result = await check();
    if (!result.ok) return result;
  }

  return { ok: true };
}
