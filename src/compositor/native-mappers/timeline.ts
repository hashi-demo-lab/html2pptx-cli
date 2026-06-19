import { A, NoNamespace, P, XAttribute, XElement } from 'openxmlsdkts';
import { buildLinearGradientRoundRect, rgbToHex, xfrm, type EmuBounds, type RgbColor } from '../../pptx/shapes.js';
import { boundsFromPx } from '../../pptx/sp-tree.js';
import type { TextBoxOptions } from '../../pptx/sp-tree.js';
import { XML_ATTR_NAME } from '../../pptx/xml-attrs.js';
import type { MapperContext, MapperResult, PxBounds } from '../component-registry.js';

export interface TimelineNode {
  index: string;
  leftPct: number;
  pillarClass?: string;
  bounds: PxBounds;
}

const PILLAR_COLORS: Record<string, { r: number; g: number; b: number }> = {
  'pillar-automation': { r: 15, g: 98, b: 254 },
  'pillar-security': { r: 218, g: 30, b: 40 },
  'pillar-lifecycle': { r: 0, g: 125, b: 121 },
  'pillar-operations': { r: 25, g: 128, b: 56 },
};

function pillarColor(classes: string[]): { r: number; g: number; b: number } {
  for (const key of Object.keys(PILLAR_COLORS)) {
    if (classes.includes(key)) return PILLAR_COLORS[key];
  }
  return PILLAR_COLORS['pillar-automation'];
}

function nodesFromMeta(meta: Record<string, unknown> | undefined): TimelineNode[] {
  if (!meta || !Array.isArray(meta.nodes)) return [];
  return meta.nodes as TimelineNode[];
}

/** Node background — `.tl-node { background: var(--cds-background) }` = #ffffff. */
const NODE_FILL: RgbColor = { r: 255, g: 255, b: 255 };
/** `.tl-node { border: 2.5px solid <pillar> }` → 2.5px * 9525 EMU/px. */
const NODE_RING_WIDTH_EMU = 23812;
/** `.tl-node { font: 600 13px/1 var(--sans); color: <pillar> }` — the centered phase digit. */
const NODE_DIGIT_FONT_PX = 13;
const NODE_DIGIT_TYPEFACE = 'IBM Plex Sans';

/**
 * Build the centered phase digit (1/2/3/4) as a text box spanning the whole node
 * box. The browser flex-centers the digit in the ring (`.tl-node` is a
 * `justify-content/align-items: center` flexbox); a generic measured run instead
 * inherits the node's left text-align and top-anchors, dropping the digit into the
 * ring's top-left corner. Centering both axes here (paragraph algn=ctr +
 * anchor=ctr, the latter because the box is single-line/non-wrap) reproduces the
 * browser. The matching `.tl-node` measure skip keeps the generic pipeline from
 * also painting the off-center copy.
 */
function digitTextBox(node: TimelineNode, color: RgbColor): { bounds: EmuBounds; options: TextBoxOptions } {
  return {
    bounds: boundsFromPx(node.bounds.x, node.bounds.y, node.bounds.w, node.bounds.h),
    options: {
      text: node.index,
      fontSizePx: NODE_DIGIT_FONT_PX,
      color,
      bold: true,
      align: 'center',
      typeface: NODE_DIGIT_TYPEFACE,
      name: `Timeline digit ${node.index}`,
    },
  };
}

/**
 * Build a `.tl-node` marker as a ring: a white-filled circle with a colored
 * outline, matching the browser. The colored phase digit (rendered as text by
 * the U4 text pipeline) then shows legibly on the white center, instead of
 * being hidden against a same-colored solid disc.
 */
function buildRingNode(shapeId: number, bounds: EmuBounds, ringColor: RgbColor, name: string): XElement {
  return new XElement(
    P.sp,
    new XElement(
      P.nvSpPr,
      new XElement(P.cNvPr, new XAttribute(NoNamespace.id, String(shapeId)), new XAttribute(XML_ATTR_NAME, name)),
      new XElement(P.cNvSpPr),
      new XElement(P.nvPr),
    ),
    new XElement(
      P.spPr,
      xfrm(bounds),
      new XElement(A.prstGeom, new XAttribute(NoNamespace.prst, 'ellipse'), new XElement(A.avLst)),
      new XElement(A.solidFill, new XElement(A.srgbClr, new XAttribute(NoNamespace.val, rgbToHex(NODE_FILL)))),
      new XElement(
        A.ln,
        new XAttribute('w', String(NODE_RING_WIDTH_EMU)),
        new XElement(A.solidFill, new XElement(A.srgbClr, new XAttribute(NoNamespace.val, rgbToHex(ringColor)))),
      ),
    ),
  );
}

/** Map `.timeline` — gradient spine (native attempt), roundRect nodes, raster connector stems. */
export function mapTimelineComponent(ctx: MapperContext): MapperResult {
  const { spec, shapeIdStart } = ctx;
  const shapes = [];
  let nextId = shapeIdStart;

  const axisBounds = (spec.meta?.axisBounds as PxBounds | undefined) ?? {
    x: spec.bounds.x + 30,
    y: spec.bounds.y + 26,
    w: Math.max(0, spec.bounds.w - 60),
    h: 3,
  };

  shapes.push(
    buildLinearGradientRoundRect(
      nextId,
      boundsFromPx(axisBounds.x, axisBounds.y, axisBounds.w, axisBounds.h),
      [
        { pos: 0, color: { r: 15, g: 98, b: 254 } },
        { pos: 72_000, color: { r: 15, g: 98, b: 254 } },
        { pos: 100_000, color: { r: 224, g: 224, b: 224 } },
      ],
      90,
      { name: 'Timeline spine', cornerAdj: 0 },
    ),
  );
  nextId += 1;

  const nodes = nodesFromMeta(spec.meta);
  const deferredTextBoxes: Array<{ bounds: EmuBounds; options: TextBoxOptions }> = [];
  for (const node of nodes) {
    const ringColor = pillarColor(node.pillarClass ? [node.pillarClass] : []);
    shapes.push(
      buildRingNode(
        nextId,
        boundsFromPx(node.bounds.x, node.bounds.y, node.bounds.w, node.bounds.h),
        ringColor,
        `Timeline node ${node.index}`,
      ),
    );
    nextId += 1;
    // Own the phase digit so it paints centered over its ring, in the pillar
    // colour, instead of the generic top-left measured copy (now skipped).
    if (node.index) {
      deferredTextBoxes.push(digitTextBox(node, ringColor));
    }
  }

  return {
    shapes,
    deferredTextBoxes,
    rasterizeSubtree: true,
    textExclusions: [
      `${spec.rootSelector} .tl-tick span`,
      `${spec.rootSelector} .tl-card`,
      `${spec.rootSelector} .tl-node`,
    ],
    nextShapeId: Math.ceil(nextId),
  };
}
