import { A, NoNamespace, P, XAttribute, XElement } from 'openxmlsdkts';
import { cssAngleToLinAng } from '../coords.js';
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
}

export function rgbToHex({ r, g, b }: RgbColor): string {
  const h = (n: number) => n.toString(16).padStart(2, '0').toUpperCase();
  return `${h(r)}${h(g)}${h(b)}`;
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
  options?: { name?: string; cornerAdj?: number },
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
      new XElement(A.solidFill, new XElement(A.srgbClr, new XAttribute(NoNamespace.val, rgbToHex(fill)))),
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
        new XElement(A.srgbClr, new XAttribute(NoNamespace.val, rgbToHex(stop.color))),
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
