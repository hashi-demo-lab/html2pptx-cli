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
  XDocument,
  XDeclaration,
  XElement,
  XNamespace,
} from 'openxmlsdkts';
import { relTargetFromSlide, resolveRelationshipTarget, type RelationshipAllocator } from './relationships.js';
import { XML_ATTR_NAME } from './xml-attrs.js';

/** Build a fresh, empty p:spTree element (root group shape, id=1, no children). */
function blankSpTree(): XElement {
  return new XElement(
    P.spTree,
    new XElement(
      P.nvGrpSpPr,
      new XElement(P.cNvPr, new XAttribute(NoNamespace.id, '1'), new XAttribute(XML_ATTR_NAME, '')),
      new XElement(P.cNvGrpSpPr),
      new XElement(P.nvPr),
    ),
    new XElement(
      P.grpSpPr,
      new XElement(
        A.xfrm,
        new XElement(A.off, new XAttribute('x', '0'), new XAttribute('y', '0')),
        new XElement(A.ext, new XAttribute('cx', '0'), new XAttribute('cy', '0')),
        new XElement(A.chOff, new XAttribute('x', '0'), new XAttribute('y', '0')),
        new XElement(A.chExt, new XAttribute('cx', '0'), new XAttribute('cy', '0')),
      ),
    ),
  );
}

function blankSlideDocument(slideName: string): XDocument {
  const spTree = blankSpTree();

  return new XDocument(
    new XDeclaration('1.0', 'utf-8', 'yes'),
    new XElement(
      P.sld,
      // Declare the canonical p/a/r namespace prefixes once at the slide root.
      // Without these, the serializer invents a fresh prefix per element
      // (xmlns:p0…xmlns:p119 on a single slide) — valid XML, accepted by the
      // OOXML validator and LibreOffice, but PowerPoint flags it and prompts for
      // repair. Declaring them here makes generated slides serialize like the
      // template's first slide (p:/a:/r:).
      new XAttribute(XNamespace.xmlns.getName('p'), P.namespace.namespaceName),
      new XAttribute(XNamespace.xmlns.getName('a'), A.namespace.namespaceName),
      new XAttribute(XNamespace.xmlns.getName('r'), R.namespace.namespaceName),
      new XElement(P.cSld, new XAttribute(XML_ATTR_NAME, slideName), spTree),
      new XElement(P.clrMapOvr, new XElement(A.masterClrMapping)),
    ),
  );
}

function nextSlideUri(existing: PmlPart[]): { uri: string; num: number } {
  let max = 0;
  for (const slide of existing) {
    const m = slide.getUri().match(/slide(\d+)\.xml$/);
    if (m) max = Math.max(max, parseInt(m[1], 10));
  }
  const num = max + 1;
  return { uri: `/ppt/slides/slide${num}.xml`, num };
}

function nextSlideId(presDoc: XDocument): number {
  const sldIdLst = presDoc.root?.element(P.sldIdLst);
  if (!sldIdLst) return 256;
  let max = 255;
  for (const sldId of sldIdLst.elements(P.sldId)) {
    const raw = sldId.attribute(NoNamespace.id)?.value;
    if (raw) max = Math.max(max, parseInt(raw, 10));
  }
  return max + 1;
}

/** Clone layout from the template's first slide and append a new slide to p:sldIdLst. */
export async function addSlide(
  pkg: PmlPackage,
  presentationPart: PmlPart,
  relAlloc: RelationshipAllocator,
): Promise<PmlPart> {
  const existingSlides = await presentationPart.slideParts();
  const layoutPart = await getSlideLayoutPart(pkg, existingSlides[0]);
  if (!layoutPart) {
    throw new Error('Template has no slide layout to clone');
  }

  const { uri: slideUri, num: slideNum } = nextSlideUri(existingSlides);
  const slideXDoc = blankSlideDocument(`Slide ${slideNum}`);
  const slidePart = pkg.addPart(slideUri, ContentType.slide, 'xml', slideXDoc) as PmlPart;

  const layoutTarget = relTargetFromSlide(slideUri, layoutPart.getUri());
  await relAlloc.addForPart(slidePart, RelationshipType.slideLayout, layoutTarget);

  const presTarget = `slides/slide${slideNum}.xml`;
  const slideRId = await relAlloc.addForPart(presentationPart, RelationshipType.slide, presTarget);

  const presDoc = await presentationPart.getXDocument();
  const sldIdLst = presDoc.root!.element(P.sldIdLst);
  if (!sldIdLst) {
    throw new Error('Presentation missing p:sldIdLst');
  }
  sldIdLst.add(
    new XElement(
      P.sldId,
      new XAttribute(NoNamespace.id, String(nextSlideId(presDoc))),
      new XAttribute(R.id, slideRId),
    ),
  );
  presentationPart.putXDocument(presDoc);

  return slidePart;
}

/** Return the spTree element for a slide part. */
export async function getSpTree(slidePart: PmlPart): Promise<XElement> {
  const xDoc = await slidePart.getXDocument();
  const spTree = xDoc.root?.element(P.cSld)?.element(P.spTree);
  if (!spTree) {
    throw new Error(`Slide ${slidePart.getUri()} missing p:spTree`);
  }
  return spTree;
}

/** Persist spTree mutations back to the slide part. */
export async function putSpTree(slidePart: PmlPart, spTree: XElement): Promise<void> {
  const xDoc = await slidePart.getXDocument();
  const cSld = xDoc.root?.element(P.cSld);
  if (!cSld) {
    throw new Error(`Slide ${slidePart.getUri()} missing p:cSld`);
  }
  const existing = cSld.element(P.spTree);
  existing?.remove();
  cSld.add(spTree);
  slidePart.putXDocument(xDoc);
}

/**
 * Reset a slide's p:spTree to a blank scaffold (no shapes/pictures).
 *
 * Used to make per-slide conversion idempotent under retry: a fresh attempt
 * starts from an empty spTree so retried shape/picture appends don't accumulate
 * (and a freshly-created SpTreeBuilder re-seeds its shape-id allocator from id=1).
 * Note: this clears the spTree only; any media parts appended by a prior failed
 * attempt remain in the package but become orphaned (unreferenced blips).
 */
export async function resetSpTree(slidePart: PmlPart): Promise<void> {
  const xDoc = await slidePart.getXDocument();
  const cSld = xDoc.root?.element(P.cSld);
  if (!cSld) {
    throw new Error(`Slide ${slidePart.getUri()} missing p:cSld`);
  }
  cSld.element(P.spTree)?.remove();
  cSld.add(blankSpTree());
  slidePart.putXDocument(xDoc);
}

/** First slide in the presentation (from template seed). */
export async function getFirstSlide(presentationPart: PmlPart): Promise<PmlPart> {
  const slides = await presentationPart.slideParts();
  if (slides.length === 0) {
    throw new Error('Presentation has no slides');
  }
  return slides[0];
}

async function getSlideLayoutPart(pkg: PmlPackage, templateSlide: PmlPart | undefined): Promise<PmlPart | undefined> {
  if (!templateSlide) return undefined;
  const rels = await templateSlide.getRelationshipsByRelationshipType(RelationshipType.slideLayout);
  const rel = rels[0];
  if (!rel) return undefined;
  const layoutUri = resolveRelationshipTarget(templateSlide.getUri(), rel.getTarget());
  return pkg.getPartByUri(layoutUri) as PmlPart | undefined;
}
