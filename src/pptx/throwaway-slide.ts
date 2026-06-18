import { A, NoNamespace, P, XAttribute, XElement } from 'openxmlsdkts';
import { getFirstSlide, putSpTree } from './slide.js';
import { openDefaultTemplateCached, writePackage } from './template.js';
import { XML_ATTR_NAME } from './xml-attrs.js';

/** Minimal valid p:spTree scaffold (group id=1 + empty grpSpPr xfrm). */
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

/**
 * Assemble a single native layer fragment into a one-slide PPTX for per-layer diff rendering.
 * Uses a fresh spTree so template placeholders and relationship state cannot leak into output.
 */
export async function writeThrowawaySlide(fragment: XElement | XElement[], outputPath: string): Promise<void> {
  const pkg = await openDefaultTemplateCached();
  const pres = await pkg.presentationPart();
  if (!pres) {
    throw new Error('Template missing presentation part');
  }

  const slide = await getFirstSlide(pres);
  const spTree = blankSpTree();
  const fragments = Array.isArray(fragment) ? fragment : [fragment];
  for (const item of fragments) {
    spTree.add(item);
  }
  await putSpTree(slide, spTree);

  await writePackage(pkg, outputPath);
}
