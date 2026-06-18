import {
  A,
  ContentType,
  NoNamespace,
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

/** Add a PNG image part and slide relationship; returns embed r:id. */
export async function addImagePart(
  pkg: PmlPackage,
  slidePart: PmlPart,
  relAlloc: RelationshipAllocator,
  imageData: Buffer | Uint8Array,
  ext: 'png' | 'jpeg' = 'png',
): Promise<{ imagePart: PmlPart; embedId: string }> {
  const imageUri = nextMediaUri(pkg, ext);
  const contentType = ext === 'png' ? ContentType.png : ContentType.jpeg;
  const base64 = Buffer.from(imageData).toString('base64');
  const imagePart = pkg.addPart(imageUri, contentType, 'base64', base64) as PmlPart;

  const target = relTargetFromSlide(slidePart.getUri(), imageUri);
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
