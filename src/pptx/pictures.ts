import { createHash } from 'node:crypto';
import {
  A,
  ContentType,
  NoNamespace,
  OpenXmlPackage,
  P,
  PmlPackage,
  PmlPart,
  R,
  RelationshipType,
  XAttribute,
  XElement,
} from 'openxmlsdkts';
import type { EmuBounds } from './shapes.js';
import { nextMediaUri, relTargetFromSlide, type RelationshipAllocator } from './relationships.js';
import { XML_ATTR_NAME } from './xml-attrs.js';

const MEDIA_URI_PREFIX = '/ppt/media/image';

/** SHA-256 over the base64 payload of an existing/new media part. */
function hashBase64(base64: string): string {
  return createHash('sha256').update(base64).digest('hex');
}

/**
 * Locate an already-embedded media part whose bytes equal `base64`.
 *
 * PowerPoint dedupes byte-identical media on repair, but we do it up front so the
 * written package carries one media part per unique image (smaller D6 footprint and
 * a G0-clean repair-delta). The index is rebuilt from the package's own media parts
 * so it stays correct regardless of how many builders/allocators touch the package.
 */
function findDuplicateMediaPart(
  pkg: OpenXmlPackage,
  base64: string,
  contentType: string,
): PmlPart | undefined {
  const wanted = hashBase64(base64);
  for (const part of pkg.getParts()) {
    const uri = part.getUri();
    if (!uri.startsWith(MEDIA_URI_PREFIX)) continue;
    if (part.getContentType() !== contentType) continue;
    if (part.getPartType() !== 'base64') continue;
    const data = part.getData();
    if (typeof data !== 'string') continue;
    if (hashBase64(data) === wanted) return part as PmlPart;
  }
  return undefined;
}

/**
 * Add a PNG image part and slide relationship; returns embed r:id.
 *
 * When the exact bytes are already embedded as a media part, that part is reused and
 * only a new slide→media relationship is added — no duplicate media part is written.
 */
export async function addImagePart(
  pkg: PmlPackage,
  slidePart: PmlPart,
  relAlloc: RelationshipAllocator,
  imageData: Buffer | Uint8Array,
  ext: 'png' | 'jpeg' = 'png',
): Promise<{ imagePart: PmlPart; embedId: string }> {
  const contentType = ext === 'png' ? ContentType.png : ContentType.jpeg;
  const base64 = Buffer.from(imageData).toString('base64');

  const existing = findDuplicateMediaPart(pkg, base64, contentType);
  const imagePart = existing ?? (pkg.addPart(nextMediaUri(pkg, ext), contentType, 'base64', base64) as PmlPart);

  const target = relTargetFromSlide(slidePart.getUri(), imagePart.getUri());
  const embedId = await relAlloc.addForPart(slidePart, RelationshipType.image, target);

  return { imagePart, embedId };
}

/** Build p:pic with r:embed blip fill at EMU bounds. */
export function buildPicture(
  shapeId: number,
  bounds: EmuBounds,
  embedRId: string,
  options?: { name?: string },
): XElement {
  return new XElement(
    P.pic,
    new XElement(
      P.nvPicPr,
      new XElement(
        P.cNvPr,
        new XAttribute(NoNamespace.id, String(shapeId)),
        new XAttribute(XML_ATTR_NAME, options?.name ?? `Picture ${shapeId}`),
      ),
      new XElement(P.cNvPicPr, new XElement(A.picLocks, new XAttribute('noChangeAspect', '1'))),
      new XElement(P.nvPr),
    ),
    new XElement(
      P.blipFill,
      new XElement(A.blip, new XAttribute(R.embed, embedRId)),
      new XElement(A.stretch, new XElement(A.fillRect)),
    ),
    new XElement(
      P.spPr,
      new XElement(
        A.xfrm,
        new XElement(A.off, new XAttribute('x', String(bounds.x)), new XAttribute('y', String(bounds.y))),
        new XElement(A.ext, new XAttribute('cx', String(bounds.cx)), new XAttribute('cy', String(bounds.cy))),
      ),
      new XElement(A.prstGeom, new XAttribute(NoNamespace.prst, 'rect'), new XElement(A.avLst)),
    ),
  );
}
