import {
  CT,
  ContentType,
  OpenXmlPackage,
  OpenXmlPart,
  PmlPackage,
  PmlPart,
  XAttribute,
  XDocument,
  XElement,
} from 'openxmlsdkts';

const RID_RE = /^rId(\d+)$/;

/** Monotonic r:id allocator across all package and part relationships. */
export class RelationshipAllocator {
  private nextNum = 1;

  constructor(private readonly pkg: PmlPackage) {}

  static async fromPackage(pkg: PmlPackage): Promise<RelationshipAllocator> {
    const alloc = new RelationshipAllocator(pkg);
    await alloc.scanExisting();
    return alloc;
  }

  private async scanExisting(): Promise<void> {
    let max = 0;
    const scanRels = async (rels: { getId(): string }[]) => {
      for (const rel of rels) {
        const m = rel.getId().match(RID_RE);
        if (m) max = Math.max(max, parseInt(m[1], 10));
      }
    };

    await scanRels(await this.pkg.getRelationships());
    for (const part of this.pkg.getParts()) {
      await scanRels(await part.getRelationships());
    }
    this.nextNum = max + 1;
  }

  nextId(): string {
    const id = `rId${this.nextNum}`;
    this.nextNum += 1;
    return id;
  }

  async addForPart(part: PmlPart, type: string, target: string): Promise<string> {
    const id = this.nextId();
    await part.addRelationship(id, type, target);
    return id;
  }
}

/** Ensure a [Content_Types].xml Override entry exists (addPart does this for new parts). */
export async function ensureContentTypeOverride(
  pkg: PmlPackage,
  partUri: string,
  contentType: string,
): Promise<void> {
  const ctPart = pkg.getPartByUri('[Content_Types].xml');
  if (!ctPart) {
    throw new Error('Package missing [Content_Types].xml');
  }
  const ctDoc = await ctPart.getXDocument();
  const root = ctDoc.root;
  if (!root) return;

  const existing = root.elements(CT.Override).find((el: XElement) => el.attribute('PartName')?.value === partUri);
  if (existing) return;

  root.add(
    new XElement(CT.Override, new XAttribute('PartName', partUri), new XAttribute('ContentType', contentType)),
  );
  ctPart.putXDocument(ctDoc);
}

/** Ensure a Default extension mapping exists (e.g. png, jpeg). */
export async function ensureContentTypeDefault(
  pkg: PmlPackage,
  extension: string,
  contentType: string,
): Promise<void> {
  const ctPart = pkg.getPartByUri('[Content_Types].xml');
  if (!ctPart) {
    throw new Error('Package missing [Content_Types].xml');
  }
  const ctDoc = await ctPart.getXDocument();
  const root = ctDoc.root;
  if (!root) return;

  const existing = root.elements(CT.Default).find((el: XElement) => el.attribute('Extension')?.value === extension);
  if (existing) return;

  root.add(
    new XElement(CT.Default, new XAttribute('Extension', extension), new XAttribute('ContentType', contentType)),
  );
  ctPart.putXDocument(ctDoc);
}

/** Resolve a relationship target to an absolute part URI. */
export function resolveRelationshipTarget(partUri: string, target: string): string {
  if (target.startsWith('/')) return target;

  const base = partUri.substring(0, partUri.lastIndexOf('/') + 1);
  const raw = `${base}${target}`;
  const segments = raw.split('/').filter((s) => s.length > 0);
  const normalized: string[] = [];
  for (const seg of segments) {
    if (seg === '..') normalized.pop();
    else if (seg !== '.') normalized.push(seg);
  }
  return `/${normalized.join('/')}`;
}

/** Relative target path from a slide part to another part URI. */
export function relTargetFromSlide(slideUri: string, targetUri: string): string {
  const slideDir = slideUri.substring(0, slideUri.lastIndexOf('/') + 1);
  const targetPath = targetUri.startsWith('/') ? targetUri.slice(1) : targetUri;
  const slidePath = slideDir.startsWith('/') ? slideDir.slice(1) : slideDir;

  const slideParts = slidePath.split('/').filter(Boolean);
  const targetParts = targetPath.split('/').filter(Boolean);

  slideParts.pop();
  let common = 0;
  while (
    common < slideParts.length &&
    common < targetParts.length &&
    slideParts[common] === targetParts[common]
  ) {
    common += 1;
  }

  const ups = slideParts.length - common;
  const prefix = ups === 0 ? './' : '../'.repeat(ups);
  const remainder = targetParts.slice(common).join('/');
  return prefix + remainder;
}

export function nextMediaUri(pkg: OpenXmlPackage, ext: string): string {
  const prefix = '/ppt/media/image';
  const existing = pkg
    .getParts()
    .map((p: OpenXmlPart) => p.getUri())
    .filter((uri: string) => uri.startsWith(prefix) && uri.endsWith(`.${ext}`));

  let n = 1;
  while (existing.includes(`${prefix}${n}.${ext}`)) {
    n += 1;
  }
  return `${prefix}${n}.${ext}`;
}

export { ContentType };
