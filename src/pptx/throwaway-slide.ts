import { XElement } from 'openxmlsdkts';
import { RelationshipAllocator } from './relationships.js';
import { getFirstSlide, getSpTree } from './slide.js';
import { SpTreeBuilder } from './sp-tree.js';
import { openTemplate, writePackage } from './template.js';

const STRUCTURE_LOCAL_NAMES = new Set(['nvGrpSpPr', 'grpSpPr']);

/** Remove visual children from spTree, keeping required group scaffolding. */
function clearVisualLayers(spTree: XElement): void {
  for (const child of spTree.elements()) {
    if (!STRUCTURE_LOCAL_NAMES.has(child.name.localName)) {
      child.remove();
    }
  }
}

/**
 * Assemble a single native layer fragment into a one-slide PPTX for per-layer diff rendering.
 */
export async function writeThrowawaySlide(fragment: XElement, outputPath: string): Promise<void> {
  const pkg = await openTemplate();
  const pres = await pkg.presentationPart();
  if (!pres) {
    throw new Error('Template missing presentation part');
  }

  const slide = await getFirstSlide(pres);
  const relAlloc = await RelationshipAllocator.fromPackage(pkg);
  const spTree = await getSpTree(slide);
  clearVisualLayers(spTree);

  const builder = new SpTreeBuilder(pkg, slide, relAlloc, spTree);
  builder.appendShape(fragment);
  await builder.finalize();

  await writePackage(pkg, outputPath);
}
