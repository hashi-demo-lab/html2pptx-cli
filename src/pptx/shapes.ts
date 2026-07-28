import { A, NoNamespace, P, XAttribute, XElement } from 'openxmlsdkts';
import { cssAngleToLinAng, pxToEmu } from '../coords.js';
import { XML_ATTR_NAME } from './xml-attrs.js';

export interface EmuBounds {
  x: number;
  y: number;
  cx: number;
  cy: number;
}

export interface RgbColor {
  r: number;
  g: number;
  b: number;
}

export interface GradientStop {
  /** OOXML position 0–100000 */
  pos: number;
  color: RgbColor;
  /** Optional alpha 0–1 (1 = opaque). Emitted as an a:alpha child when < 1. */
  alpha?: number;
}

export function rgbToHex({ r, g, b }: RgbColor): string {
  const h = (n: number) => n.toString(16).padStart(2, '0').toUpperCase();
  return `${h(r)}${h(g)}${h(b)}`;
}

/**
 * Build an a:srgbClr element, attaching an a:alpha child when `alpha` is below
 * 1. DrawingML alpha is a thousandths-of-a-percent value (0–100000), so a CSS
 * 0–1 alpha maps as `round(alpha * 100000)`.
 */
function srgbClr(color: RgbColor, alpha?: number): XElement {
  const el = new XElement(A.srgbClr, new XAttribute(NoNamespace.val, rgbToHex(color)));
  if (alpha !== undefined && alpha < 1) {
    const val = Math.max(0, Math.min(100_000, Math.round(alpha * 100_000)));
    el.add(new XElement(A.alpha, new XAttribute(NoNamespace.val, String(val))));
  }
  return el;
}

export function xfrm(bounds: EmuBounds): XElement {
  return new XElement(
    A.xfrm,
    new XElement(A.off, new XAttribute('x', String(bounds.x)), new XAttribute('y', String(bounds.y))),
    new XElement(A.ext, new XAttribute('cx', String(bounds.cx)), new XAttribute('cy', String(bounds.cy))),
  );
}

/** p:graphicFrame transform — must use presentation xfrm, not a:xfrm under spPr. */
export function graphicFrameXfrm(bounds: EmuBounds): XElement {
  return new XElement(
    P.xfrm,
    new XElement(A.off, new XAttribute('x', String(bounds.x)), new XAttribute('y', String(bounds.y))),
    new XElement(A.ext, new XAttribute('cx', String(bounds.cx)), new XAttribute('cy', String(bounds.cy))),
  );
}

function roundRectGeom(cornerAdj?: number): XElement {
  // A roundRect with NO adj inherits PowerPoint's preset default of 16667
  // (~16.7% of the short side) - a heavy curve. Square-cornered cards therefore
  // rendered with dramatically rounded corners, which only became visible once
  // shapes started carrying a border. An explicit 0 is not the same as omitting
  // the value, so callers must be able to say "no rounding" and be believed.
  if (cornerAdj === 0) {
    return new XElement(
      A.prstGeom,
      new XAttribute(NoNamespace.prst, 'rect'),
      new XElement(A.avLst),
    );
  }
  const geom = new XElement(A.prstGeom, new XAttribute(NoNamespace.prst, 'roundRect'), new XElement(A.avLst));
  if (cornerAdj !== undefined) {
    geom.element(A.avLst)!.add(new XElement(A.gd, new XAttribute(XML_ATTR_NAME, 'adj'), new XAttribute('fmla', `val ${cornerAdj}`)));
  }
  return geom;
}

/** Build p:sp with solid-fill roundRect. */
export function buildSolidRoundRect(
  shapeId: number,
  bounds: EmuBounds,
  fill: RgbColor,
  options?: {
    name?: string;
    cornerAdj?: number;
    fillAlpha?: number;
    /** Uniform CSS border -> a:ln stroke. Omitted shapes stay unstroked. */
    stroke?: { color: RgbColor; widthPx: number; alpha?: number };
  },
): XElement {
  return new XElement(
    P.sp,
    new XElement(
      P.nvSpPr,
      new XElement(
        P.cNvPr,
        new XAttribute(NoNamespace.id, String(shapeId)),
        new XAttribute(XML_ATTR_NAME, options?.name ?? `Shape ${shapeId}`),
      ),
      new XElement(P.cNvSpPr),
      new XElement(P.nvPr),
    ),
    new XElement(
      P.spPr,
      xfrm(bounds),
      roundRectGeom(options?.cornerAdj),
      new XElement(A.solidFill, srgbClr(fill, options?.fillAlpha)),
      ...(options?.stroke
        ? [new XElement(
            A.ln,
            new XAttribute('w', String(Math.max(1, Math.round(pxToEmu(options.stroke.widthPx))))),
            new XElement(A.solidFill, srgbClr(options.stroke.color, options.stroke.alpha)),
          )]
        : []),
    ),
  );
}

/** Build p:sp with linear gradFill roundRect (a:gsLst + a:lin@ang). */
export function buildLinearGradientRoundRect(
  shapeId: number,
  bounds: EmuBounds,
  stops: GradientStop[],
  cssAngleDeg: number,
  options?: { name?: string; cornerAdj?: number },
): XElement {
  const gsLst = new XElement(A.gsLst);
  for (const stop of stops) {
    gsLst.add(
      new XElement(
        A.gs,
        new XAttribute(NoNamespace.pos, String(stop.pos)),
        srgbClr(stop.color, stop.alpha),
      ),
    );
  }

  return new XElement(
    P.sp,
    new XElement(
      P.nvSpPr,
      new XElement(
        P.cNvPr,
        new XAttribute(NoNamespace.id, String(shapeId)),
        new XAttribute(XML_ATTR_NAME, options?.name ?? `Shape ${shapeId}`),
      ),
      new XElement(P.cNvSpPr),
      new XElement(P.nvPr),
    ),
    new XElement(
      P.spPr,
      xfrm(bounds),
      roundRectGeom(options?.cornerAdj),
      new XElement(
        A.gradFill,
        gsLst,
        new XElement(
          A.lin,
          new XAttribute(NoNamespace.ang, String(cssAngleToLinAng(cssAngleDeg))),
          new XAttribute('scaled', '1'),
        ),
      ),
    ),
  );
}
