import { describe, it, expect } from 'vitest';
import { A, P } from 'openxmlsdkts';
import { mapTimelineComponent } from '../../src/compositor/native-mappers/timeline.js';
import { mapTagComponent, TAG_PALETTE } from '../../src/compositor/native-mappers/tags.js';
import { boundsFromPx } from '../../src/pptx/sp-tree.js';

describe('timeline mapper', () => {
  it('renders phase nodes as white-filled rings with a coloured outline so the digit shows', () => {
    const result = mapTimelineComponent({
      spec: {
        id: 'timeline',
        rootSelector: '.timeline',
        bounds: { x: 100, y: 180, w: 1080, h: 200 },
        classes: ['timeline'],
        tagName: 'DIV',
        meta: {
          nodes: [
            { index: '1', leftPct: 12.5, pillarClass: 'pillar-automation', bounds: { x: 200, y: 250, w: 28, h: 28 } },
            { index: '2', leftPct: 37.5, pillarClass: 'pillar-security', bounds: { x: 500, y: 250, w: 28, h: 28 } },
          ],
        },
      },
      shapeIdStart: 2,
    });

    // spine + 2 nodes.
    const nodeShapes = result.shapes.filter((s) =>
      String(s.element(P.nvSpPr)?.element(P.cNvPr)?.attribute('name')?.value ?? '').startsWith('Timeline node'),
    );
    expect(nodeShapes).toHaveLength(2);

    const node1 = nodeShapes[0];
    const spPr = node1.element(P.spPr);

    // Geometry is an ellipse (circular ring), not a solid disc fill colour.
    expect(spPr?.element(A.prstGeom)?.attribute('prst')?.value).toBe('ellipse');

    // Fill is white so the coloured digit text is legible on top.
    const fillHex = spPr?.element(A.solidFill)?.element(A.srgbClr)?.attribute('val')?.value;
    expect(fillHex).toBe('FFFFFF');

    // Outline (a:ln) carries the pillar colour (automation blue 0F62FE) with a non-zero width.
    const ln = spPr?.element(A.ln);
    expect(ln).toBeDefined();
    expect(Number(ln?.attribute('w')?.value)).toBeGreaterThan(0);
    expect(ln?.element(A.solidFill)?.element(A.srgbClr)?.attribute('val')?.value).toBe('0F62FE');

    // Second node uses the security red.
    const ln2 = nodeShapes[1].element(P.spPr)?.element(A.ln);
    expect(ln2?.element(A.solidFill)?.element(A.srgbClr)?.attribute('val')?.value).toBe('DA1E28');
  });

  it('owns each phase digit as a centred text box over the ring, in the pillar colour', () => {
    const result = mapTimelineComponent({
      spec: {
        id: 'timeline',
        rootSelector: '.timeline',
        bounds: { x: 100, y: 180, w: 1080, h: 200 },
        classes: ['timeline'],
        tagName: 'DIV',
        meta: {
          nodes: [
            { index: '1', leftPct: 12.5, pillarClass: 'pillar-automation', bounds: { x: 200, y: 250, w: 28, h: 28 } },
            { index: '2', leftPct: 37.5, pillarClass: 'pillar-security', bounds: { x: 500, y: 250, w: 28, h: 28 } },
          ],
        },
      },
      shapeIdStart: 2,
    });

    // One deferred text box per node, carrying the digit text.
    expect(result.deferredTextBoxes).toHaveLength(2);
    expect(result.deferredTextBoxes?.map((tb) => tb.options.text)).toEqual(['1', '2']);

    const digit1 = result.deferredTextBoxes?.[0];
    // Horizontally centred (paragraph algn=ctr). Vertical centring comes from the
    // single-line text box's anchor=ctr in sp-tree (wrap left unset → not wrapped).
    expect(digit1?.options.align).toBe('center');
    expect(digit1?.options.wrap).toBeUndefined();
    // Box spans the whole node so the centred digit lands on the ring centre.
    const node1Bounds = boundsFromPx(200, 250, 28, 28);
    expect(digit1?.bounds).toEqual(node1Bounds);
    // Digit colour matches its ring (automation blue 0F62FE).
    expect(digit1?.options.color).toEqual({ r: 15, g: 98, b: 254 });

    // Second digit takes the security red, matching its ring outline.
    expect(result.deferredTextBoxes?.[1].options.color).toEqual({ r: 218, g: 30, b: 40 });
  });
});

describe('tag mapper', () => {
  it('uses the #E0E0E0 layer-02 fill for tag-info so chips stay distinct from #F4F4F4 cards', () => {
    expect(TAG_PALETTE['tag-info']).toEqual({ r: 224, g: 224, b: 224 });
    // calc-tag-demand stays #F4F4F4: #E0E0E0 (its CSS value) regressed slide 21's diff.
    expect(TAG_PALETTE['calc-tag-demand']).toEqual({ r: 244, g: 244, b: 244 });

    const result = mapTagComponent({
      spec: {
        id: 'tag-0',
        rootSelector: '.tag',
        bounds: { x: 560, y: 210, w: 50, h: 22 },
        classes: ['tag', 'tag-info'],
        tagName: 'SPAN',
      },
      shapeIdStart: 4,
    });

    const fillHex = result.shapes[0].element(P.spPr)?.element(A.solidFill)?.element(A.srgbClr)?.attribute('val')?.value;
    expect(fillHex).toBe('E0E0E0');
  });
});
