import type { XElement, XName } from 'ltxmlts';

/** Monotonic cNvPr@id allocator per slide (spTree root uses id=1). */
export class ShapeIdAllocator {
  private nextId = 2;

  allocate(): number {
    const id = this.nextId;
    this.nextId += 1;
    return id;
  }

  /** Scan existing spTree children and continue above the highest cNvPr@id. */
  seedFromSpTree(spTree: XElement, cNvPrName: XName): void {
    let max = 1;
    for (const child of spTree.elements()) {
      const cNvPr = child.descendants(cNvPrName).find((el) => el.name === cNvPrName);
      if (!cNvPr) continue;
      const raw = cNvPr.attribute('id')?.value;
      if (raw) max = Math.max(max, parseInt(raw, 10));
    }
    this.nextId = max + 1;
  }
}
