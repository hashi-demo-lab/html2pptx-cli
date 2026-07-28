import { A, NoNamespace, P, PmlPackage, PmlPart, XAttribute, XElement } from 'openxmlsdkts';
import { pxToFontSz, pxToEmu } from '../coords.js';
import { ShapeIdAllocator } from './ids.js';
import { addImagePart, buildPicture } from './pictures.js';
import { XML_ATTR_NAME } from './xml-attrs.js';
import { RelationshipAllocator } from './relationships.js';
import { getSpTree, putSpTree } from './slide.js';
import { rgbToHex } from './shapes.js';
import type { EmuBounds, RgbColor } from './shapes.js';

/** One formatted fragment of a multi-run paragraph (see TextBoxOptions.runs). */
export interface TextRunSpec {
  text: string;
  fontSizePx?: number;
  color?: RgbColor;
  bold?: boolean;
  letterSpacingPx?: number;
  typeface?: string;
}

export interface TextBoxOptions {
  text: string;
  fontSizePx?: number;
  color?: RgbColor;
  bold?: boolean;
  align?: string;
  /** CSS letter-spacing in px; emitted as a:rPr@spc (1/100 pt). */
  letterSpacingPx?: number;
  typeface?: string;
  name?: string;
  /**
   * When set, the paragraph is emitted as this sequence of individually
   * formatted <a:r> runs and `text`/run-level options above are ignored for
   * content. Used to compose same-line inline fragments (a bold lead-in and the
   * sentence that follows it) into ONE box: as separate wrap="none" boxes their
   * rendered widths can exceed the measured widths (font substitution), making
   * neighbouring boxes overprint each other. In a single paragraph PowerPoint
   * lays the runs sequentially, so glyphs can never collide.
   */
  runs?: TextRunSpec[];
  /**
   * Wrap text to the box width (a:bodyPr@wrap="square") instead of letting it
   * overflow on a single line (the default "none"). Set for measured runs whose
   * box spans multiple text lines — e.g. before/after bullets — so PowerPoint
   * reflows them inside the column instead of bleeding off the slide edge.
   */
  wrap?: boolean;
}

/**
 * Ordered append API for p:spTree.
 * Visual layers (back→front) are appended immediately; text boxes are deferred to the end.
 */
export class SpTreeBuilder {
  private readonly idAlloc = new ShapeIdAllocator();
  private readonly pendingText: XElement[] = [];

  constructor(
    private readonly pkg: PmlPackage,
    private readonly slidePart: PmlPart,
    private readonly relAlloc: RelationshipAllocator,
    private spTree: XElement,
  ) {
    this.idAlloc.seedFromSpTree(spTree, P.cNvPr);
  }

  static async create(
    pkg: PmlPackage,
    slidePart: PmlPart,
    relAlloc: RelationshipAllocator,
  ): Promise<SpTreeBuilder> {
    const spTree = await getSpTree(slidePart);
    return new SpTreeBuilder(pkg, slidePart, relAlloc, spTree);
  }

  /** Append a pre-built p:sp (visual layer). */
  appendShape(shape: XElement): void {
    this.spTree.add(shape);
  }

  /** Append p:pic from a PNG buffer at EMU bounds. */
  async appendPicture(imageData: Buffer | Uint8Array, bounds: EmuBounds, name?: string): Promise<void> {
    const shapeId = this.idAlloc.allocate();
    const { embedId } = await addImagePart(this.pkg, this.slidePart, this.relAlloc, imageData);
    this.spTree.add(buildPicture(shapeId, bounds, embedId, { name }));
  }

  /** Queue a text box (p:sp txBox="1") — flushed after visual layers. */
  appendTextBox(bounds: EmuBounds, options: TextBoxOptions): void {
    const shapeId = this.idAlloc.allocate();
    this.pendingText.push(buildTextBox(shapeId, bounds, options));
  }

  /** Append p:grpSp containing child shape elements. */
  appendGroup(bounds: EmuBounds, children: XElement[], name?: string): void {
    const shapeId = this.idAlloc.allocate();
    const grp = new XElement(
      P.grpSp,
      new XElement(
        P.nvGrpSpPr,
        new XElement(
          P.cNvPr,
          new XAttribute(NoNamespace.id, String(shapeId)),
          new XAttribute(XML_ATTR_NAME, name ?? `Group ${shapeId}`),
        ),
        new XElement(P.cNvGrpSpPr),
        new XElement(P.nvPr),
      ),
      new XElement(
        P.grpSpPr,
        new XElement(
          A.xfrm,
          new XElement(A.off, new XAttribute('x', String(bounds.x)), new XAttribute('y', String(bounds.y))),
          new XElement(A.ext, new XAttribute('cx', String(bounds.cx)), new XAttribute('cy', String(bounds.cy))),
          new XElement(A.chOff, new XAttribute('x', String(bounds.x)), new XAttribute('y', String(bounds.y))),
          new XElement(A.chExt, new XAttribute('cx', String(bounds.cx)), new XAttribute('cy', String(bounds.cy))),
        ),
      ),
    );
    for (const child of children) {
      grp.add(child);
    }
    this.spTree.add(grp);
  }

  /** Flush deferred text boxes and persist spTree to the slide part. */
  async finalize(): Promise<void> {
    for (const tx of this.pendingText) {
      this.spTree.add(tx);
    }
    this.pendingText.length = 0;
    await putSpTree(this.slidePart, this.spTree);
  }

  getIdAllocator(): ShapeIdAllocator {
    return this.idAlloc;
  }

  getSpTree(): XElement {
    return this.spTree;
  }
}

function buildTextBox(shapeId: number, bounds: EmuBounds, options: TextBoxOptions): XElement {
  const sz = pxToFontSz(options.fontSizePx ?? 16);
  const color = options.color ?? { r: 0, g: 0, b: 0 };

  const rPrAttrs = [
    new XAttribute('lang', 'en-US'),
    new XAttribute('sz', String(sz)),
    new XAttribute('dirty', '0'),
  ];
  if (options.bold) {
    rPrAttrs.push(new XAttribute('b', '1'));
  }
  // CSS letter-spacing (px) → a:rPr@spc in 1/100 pt (1px = 0.75pt). Carbon labels
  // use tracking; dropping it narrows runs and drifts text horizontally.
  if (options.letterSpacingPx) {
    rPrAttrs.push(new XAttribute('spc', String(Math.round(options.letterSpacingPx * 75))));
  }
  const rPrChildren = [
    new XElement(A.solidFill, new XElement(A.srgbClr, new XAttribute(NoNamespace.val, rgbToHex(color)))),
    ...(options.typeface ? [new XElement(A.latin, new XAttribute(NoNamespace.typeface, options.typeface))] : []),
  ];
  const align = options.align === 'center'
    ? 'ctr'
    : options.align === 'right' || options.align === 'end'
      ? 'r'
      : options.align === 'justify'
        ? 'just'
        : undefined;
  const runElement = (spec: TextRunSpec): XElement => {
    const rSz = pxToFontSz(spec.fontSizePx ?? options.fontSizePx ?? 16);
    const rColor = spec.color ?? color;
    const attrs = [
      new XAttribute('lang', 'en-US'),
      new XAttribute('sz', String(rSz)),
      new XAttribute('dirty', '0'),
    ];
    if (spec.bold) attrs.push(new XAttribute('b', '1'));
    if (spec.letterSpacingPx) {
      attrs.push(new XAttribute('spc', String(Math.round(spec.letterSpacingPx * 75))));
    }
    const children = [
      new XElement(A.solidFill, new XElement(A.srgbClr, new XAttribute(NoNamespace.val, rgbToHex(rColor)))),
      ...(spec.typeface ? [new XElement(A.latin, new XAttribute(NoNamespace.typeface, spec.typeface))] : []),
    ];
    return new XElement(A.r, new XElement(A.rPr, ...attrs, ...children), new XElement(A.t, spec.text));
  };

  const paragraphChildren: XElement[] = [];
  if (align) {
    paragraphChildren.push(new XElement(A.pPr, new XAttribute('algn', align)));
  }
  if (options.runs && options.runs.length > 0) {
    paragraphChildren.push(...options.runs.map(runElement));
  } else {
    paragraphChildren.push(
      new XElement(
        A.r,
        new XElement(A.rPr, ...rPrAttrs, ...rPrChildren),
        new XElement(A.t, options.text),
      ),
    );
  }
  paragraphChildren.push(new XElement(A.endParaRPr, new XAttribute('lang', 'en-US')));

  return new XElement(
    P.sp,
    new XElement(
      P.nvSpPr,
      new XElement(
        P.cNvPr,
        new XAttribute(NoNamespace.id, String(shapeId)),
        new XAttribute(XML_ATTR_NAME, options.name ?? `TextBox ${shapeId}`),
      ),
      new XElement(P.cNvSpPr, new XAttribute(NoNamespace.txBox, '1')),
      new XElement(P.nvPr),
    ),
    new XElement(
      P.spPr,
      new XElement(
        A.xfrm,
        new XElement(A.off, new XAttribute('x', String(bounds.x)), new XAttribute('y', String(bounds.y))),
        new XElement(A.ext, new XAttribute('cx', String(bounds.cx)), new XAttribute('cy', String(bounds.cy))),
      ),
      new XElement(A.prstGeom, new XAttribute(NoNamespace.prst, 'rect'), new XElement(A.avLst)),
      new XElement(A.noFill),
    ),
    new XElement(
      P.txBody,
      new XElement(
        A.bodyPr,
        new XAttribute('wrap', options.wrap ? 'square' : 'none'),
        new XAttribute('rtlCol', '0'),
        // measure.ts gives each single-line run the full line-box (line-height)
        // as its bounds; the browser centres the glyph in that box via half-
        // leading, so top-anchoring lifts the text ~half a leading above where
        // the browser paints it (a constant per-line ghost on dense text).
        // Centre single-line runs to match; wrapped runs stay top-anchored so
        // their first line starts at the box top like the browser's block.
        new XAttribute('anchor', options.wrap ? 't' : 'ctr'),
        new XAttribute('lIns', '0'),
        new XAttribute('tIns', '0'),
        new XAttribute('rIns', '0'),
        new XAttribute('bIns', '0'),
      ),
      new XElement(A.lstStyle),
      new XElement(
        A.p,
        ...paragraphChildren,
      ),
    ),
  );
}

/** Convenience: EMU bounds from CSS px coordinates. */
export function boundsFromPx(x: number, y: number, w: number, h: number): EmuBounds {
  return {
    x: pxToEmu(x, 'x'),
    y: pxToEmu(y, 'y'),
    cx: pxToEmu(w, 'size'),
    cy: pxToEmu(h, 'size'),
  };
}

export async function appendShape(slidePart: PmlPart, shape: XElement): Promise<void> {
  const spTree = await getSpTree(slidePart);
  spTree.add(shape);
  await putSpTree(slidePart, spTree);
}

export async function appendPicture(
  pkg: PmlPackage,
  slidePart: PmlPart,
  relAlloc: RelationshipAllocator,
  imageData: Buffer | Uint8Array,
  bounds: EmuBounds,
  name?: string,
): Promise<void> {
  const builder = await SpTreeBuilder.create(pkg, slidePart, relAlloc);
  await builder.appendPicture(imageData, bounds, name);
  await builder.finalize();
}

export async function appendTextBox(
  pkg: PmlPackage,
  slidePart: PmlPart,
  relAlloc: RelationshipAllocator,
  bounds: EmuBounds,
  options: TextBoxOptions,
): Promise<void> {
  const builder = await SpTreeBuilder.create(pkg, slidePart, relAlloc);
  builder.appendTextBox(bounds, options);
  await builder.finalize();
}

export async function appendGroup(
  pkg: PmlPackage,
  slidePart: PmlPart,
  relAlloc: RelationshipAllocator,
  bounds: EmuBounds,
  children: XElement[],
  name?: string,
): Promise<void> {
  const builder = await SpTreeBuilder.create(pkg, slidePart, relAlloc);
  builder.appendGroup(bounds, children, name);
  await builder.finalize();
}
