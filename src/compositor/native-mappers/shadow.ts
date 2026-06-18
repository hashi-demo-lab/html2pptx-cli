import { A, NoNamespace, P, XAttribute, XElement } from 'openxmlsdkts';
import { pxToEmu } from '../../coords.js';
import { parseBoxShadow } from './css-utils.js';

function rgbToHex(r: number, g: number, b: number): string {
  const h = (n: number) => n.toString(16).padStart(2, '0').toUpperCase();
  return `${h(r)}${h(g)}${h(b)}`;
}

/**
 * Attach a:outerShdw to an existing p:sp when box-shadow is present.
 * Returns the same shape element (mutated) or null when shadow is unmappable.
 */
export function applyOuterShadow(shape: XElement, boxShadow: string): XElement | null {
  const shadow = parseBoxShadow(boxShadow);
  if (!shadow) return null;

  const spPr = shape.element(P.spPr);
  if (!spPr) return null;

  const alphaPct = Math.round(Math.max(0, Math.min(1, shadow.color.alpha)) * 100_000);
  const blurRad = Math.max(0, pxToEmu(shadow.blur, 'size'));
  const dist = Math.max(0, pxToEmu(Math.hypot(shadow.offsetX, shadow.offsetY), 'size'));
  const dirAng = Math.round(
    ((90 - (Math.atan2(shadow.offsetY, shadow.offsetX) * 180) / Math.PI + 360) % 360) * 60_000,
  );

  const effectLst = new XElement(
    A.effectLst,
    new XElement(
      A.outerShdw,
      new XAttribute(NoNamespace.blurRad, String(blurRad)),
      new XAttribute(NoNamespace.dist, String(dist)),
      new XAttribute(NoNamespace.dir, String(dirAng)),
      new XAttribute(NoNamespace.algn, 'bl'),
      new XAttribute('rotWithShape', '0'),
      new XElement(
        A.srgbClr,
        new XAttribute(NoNamespace.val, rgbToHex(shadow.color.r, shadow.color.g, shadow.color.b)),
        new XElement(A.alpha, new XAttribute(NoNamespace.val, String(alphaPct))),
      ),
    ),
  );

  spPr.add(effectLst);
  return shape;
}
