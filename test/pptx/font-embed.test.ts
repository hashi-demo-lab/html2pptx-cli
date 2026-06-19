import { describe, it, expect, beforeEach, afterEach } from 'vitest';
import { execFile } from 'node:child_process';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { promisify } from 'node:util';
import { RelationshipAllocator } from '../../src/pptx/relationships.js';
import { addSlide, getFirstSlide } from '../../src/pptx/slide.js';
import { SpTreeBuilder, boundsFromPx } from '../../src/pptx/sp-tree.js';
import { openTemplate, writePackage } from '../../src/pptx/template.js';
import { validatePptxOutput } from '../../src/pptx/validate-output.js';
import {
  IBM_PLEX_FONT_FACES,
  addFontContentTypesXml,
  addFontRelationshipsXml,
  buildEmbeddedFontListXml,
  collectUsedTypefaces,
  injectEmbeddedFontListXml,
  resolveEmbeddedFonts,
} from '../../src/pptx/font-embed.js';

const execFileAsync = promisify(execFile);
const REPO_ROOT = path.resolve(fileURLToPath(import.meta.url), '../../..');
const FONT_DIR = path.join(REPO_ROOT, 'fixtures', 'sample-deck', 'fonts');

function zipEntryPattern(entry: string): string {
  return entry.replace(/[[\]*?]/g, (char) => `\\${char}`);
}

async function readZipPart(pptxPath: string, entry: string): Promise<string> {
  const { stdout } = await execFileAsync('unzip', ['-p', pptxPath, zipEntryPattern(entry)], {
    maxBuffer: 64 * 1024 * 1024,
  });
  return stdout;
}

async function fixtureFontsAvailable(): Promise<boolean> {
  try {
    await fs.access(path.join(FONT_DIR, 'IBMPlexSans-Regular.ttf'));
    return true;
  } catch {
    return false;
  }
}

describe('font-embed XML transforms', () => {
  it('collects typeface names from both quote styles', () => {
    const xmls = [
      "<a:latin typeface='IBM Plex Sans' /><a:latin typeface='IBM Plex Mono' />",
      '<a:latin typeface="IBM Plex Sans" /><a:latin typeface="Arial" />',
    ];
    const used = collectUsedTypefaces(xmls);
    expect(used).toEqual(new Set(['IBM Plex Sans', 'IBM Plex Mono', 'Arial']));
  });

  it('resolves only the registered faces actually used by the deck', async () => {
    if (!(await fixtureFontsAvailable())) return; // fixture not copied in
    const used = new Set(['IBM Plex Sans']); // Mono not used here
    const embedded = await resolveEmbeddedFonts(used, IBM_PLEX_FONT_FACES, 50);
    expect(embedded).toBeDefined();
    expect(embedded!.fonts).toHaveLength(1);
    expect(embedded!.fonts[0].typeface).toBe('IBM Plex Sans');
    // Sans embeds a regular + bold slot.
    expect(embedded!.fonts[0].slots.map((s) => s.slot)).toEqual(['regular', 'bold']);
    expect(embedded!.fonts[0].slots.map((s) => s.relId)).toEqual(['rId50', 'rId51']);
    expect(embedded!.parts.map((p) => p.partName)).toEqual([
      'ppt/fonts/font1.fntdata',
      'ppt/fonts/font2.fntdata',
    ]);
  });

  it('returns undefined when no used typeface is registered', async () => {
    if (!(await fixtureFontsAvailable())) return;
    const embedded = await resolveEmbeddedFonts(new Set(['Arial']), IBM_PLEX_FONT_FACES, 1);
    expect(embedded).toBeUndefined();
  });

  it('builds embeddedFontLst markup referencing slots by rId', () => {
    const fonts = [
      {
        typeface: 'IBM Plex Sans',
        slots: [
          { slot: 'regular' as const, partName: 'ppt/fonts/font1.fntdata', relId: 'rId85', data: Buffer.alloc(0) },
          { slot: 'bold' as const, partName: 'ppt/fonts/font2.fntdata', relId: 'rId86', data: Buffer.alloc(0) },
        ],
      },
    ];
    const xml = buildEmbeddedFontListXml(fonts);
    expect(xml).toBe(
      "<p:embeddedFontLst><p:embeddedFont><p:font typeface='IBM Plex Sans' />" +
        "<p:regular r:id='rId85' /><p:bold r:id='rId86' /></p:embeddedFont></p:embeddedFontLst>",
    );
  });

  it('injects the font list after notesSz and sets embedTrueTypeFonts', () => {
    const pres =
      "<p:presentation xmlns:p='..' saveSubsetFonts='1'>" +
      "<p:sldIdLst /><p:sldSz cx='1' cy='1' /><p:notesSz cx='2' cy='2' />" +
      '<p:defaultTextStyle /></p:presentation>';
    const out = injectEmbeddedFontListXml(pres, '<p:embeddedFontLst />');
    expect(out).toContain("embedTrueTypeFonts='1'");
    // Schema order: notesSz < embeddedFontLst < defaultTextStyle.
    const notes = out.indexOf('</p:notesSz>') >= 0 ? out.indexOf('</p:notesSz>') : out.indexOf('<p:notesSz');
    expect(out.indexOf('<p:embeddedFontLst')).toBeGreaterThan(notes);
    expect(out.indexOf('<p:embeddedFontLst')).toBeLessThan(out.indexOf('<p:defaultTextStyle'));
  });

  it('does not duplicate embedTrueTypeFonts when already present', () => {
    const pres = "<p:presentation embedTrueTypeFonts='1'><p:notesSz cx='2' cy='2' /></p:presentation>";
    const out = injectEmbeddedFontListXml(pres, '<p:embeddedFontLst />');
    expect(out.match(/embedTrueTypeFonts=/g)).toHaveLength(1);
  });

  it('appends font relationships and content-type overrides', () => {
    const embedded = {
      parts: [{ partName: 'ppt/fonts/font1.fntdata', data: Buffer.alloc(0) }],
      fonts: [
        {
          typeface: 'IBM Plex Sans',
          slots: [
            { slot: 'regular' as const, partName: 'ppt/fonts/font1.fntdata', relId: 'rId85', data: Buffer.alloc(0) },
          ],
        },
      ],
    };
    const rels = addFontRelationshipsXml(
      '<Relationships xmlns="urn:x"><Relationship Id="rId1" /></Relationships>',
      embedded,
    );
    expect(rels).toContain('Id="rId85"');
    expect(rels).toContain('Target="fonts/font1.fntdata"');
    expect(rels.endsWith('</Relationships>')).toBe(true);

    const ct = addFontContentTypesXml('<Types xmlns="urn:x"></Types>', embedded);
    expect(ct).toContain('PartName="/ppt/fonts/font1.fntdata"');
    expect(ct).toContain('ContentType="application/x-fontdata"');
    expect(ct.endsWith('</Types>')).toBe(true);
  });
});

describe('font embedding through writePackage', () => {
  let tmpDir: string;

  beforeEach(async () => {
    tmpDir = await fs.mkdtemp(path.join(os.tmpdir(), 'html2pptx-fontembed-'));
  });

  afterEach(async () => {
    await fs.rm(tmpDir, { recursive: true, force: true });
  });

  it('embeds deck fonts into a multi-slide deck and stays schema-valid', async () => {
    if (!(await fixtureFontsAvailable())) return;

    const pkg = await openTemplate();
    const pres = (await pkg.presentationPart())!;
    const relAlloc = await RelationshipAllocator.fromPackage(pkg);

    const slide1 = await getFirstSlide(pres);
    const b1 = await SpTreeBuilder.create(pkg, slide1, relAlloc);
    b1.appendTextBox(boundsFromPx(10, 10, 400, 50), {
      text: 'Heading',
      typeface: 'IBM Plex Sans',
      bold: true,
    });
    b1.appendTextBox(boundsFromPx(10, 70, 400, 50), {
      text: 'mono label',
      typeface: 'IBM Plex Mono',
    });
    await b1.finalize();

    const slide2 = await addSlide(pkg, pres, relAlloc);
    const b2 = await SpTreeBuilder.create(pkg, slide2, relAlloc);
    b2.appendTextBox(boundsFromPx(10, 10, 400, 50), {
      text: 'Body copy',
      typeface: 'IBM Plex Sans',
    });
    await b2.finalize();

    const outPath = path.join(tmpDir, 'embedded.pptx');
    await writePackage(pkg, outPath);

    // Schema-valid (the "will PowerPoint repair?" gate).
    const result = await validatePptxOutput(outPath);
    expect(result.ok, result.message).toBe(true);

    // .fntdata parts present (Sans regular + bold, Mono regular = 3).
    const entries = (await execFileAsync('unzip', ['-Z1', outPath])).stdout.split('\n').filter(Boolean);
    const fontParts = entries.filter((e) => /^ppt\/fonts\/font\d+\.fntdata$/.test(e));
    expect(fontParts).toHaveLength(3);

    // presentation.xml: embedTrueTypeFonts + both typefaces wired in schema order.
    const presXml = await readZipPart(outPath, 'ppt/presentation.xml');
    expect(presXml).toContain('embedTrueTypeFonts=');
    expect(presXml).toContain('<p:embeddedFontLst>');
    expect(presXml).toContain("typeface='IBM Plex Sans'");
    expect(presXml).toContain("typeface='IBM Plex Mono'");
    expect(presXml.indexOf('<p:embeddedFontLst')).toBeLessThan(presXml.indexOf('<p:defaultTextStyle'));
    const notesEnd = presXml.indexOf('</p:notesSz>') >= 0
      ? presXml.indexOf('</p:notesSz>')
      : presXml.indexOf('<p:notesSz');
    expect(presXml.indexOf('<p:embeddedFontLst')).toBeGreaterThan(notesEnd);

    // rels reference the font parts with unique ids.
    const relsXml = await readZipPart(outPath, 'ppt/_rels/presentation.xml.rels');
    const fontRelCount = (relsXml.match(/relationships\/font/g) ?? []).length;
    expect(fontRelCount).toBe(3);
    const ids = [...relsXml.matchAll(/Id="([^"]+)"/g)].map((m) => m[1]);
    expect(new Set(ids).size).toBe(ids.length);

    // content types declare the parts.
    const ct = await readZipPart(outPath, '[Content_Types].xml');
    expect((ct.match(/application\/x-fontdata/g) ?? []).length).toBe(3);
  });

  it('does not embed fonts into a single-slide deck (throwaway gate)', async () => {
    const pkg = await openTemplate();
    const pres = (await pkg.presentationPart())!;
    const relAlloc = await RelationshipAllocator.fromPackage(pkg);
    const slide = await getFirstSlide(pres);
    const builder = await SpTreeBuilder.create(pkg, slide, relAlloc);
    builder.appendTextBox(boundsFromPx(10, 10, 400, 50), {
      text: 'Heading',
      typeface: 'IBM Plex Sans',
    });
    await builder.finalize();

    const outPath = path.join(tmpDir, 'single.pptx');
    await writePackage(pkg, outPath);

    const entries = (await execFileAsync('unzip', ['-Z1', outPath])).stdout.split('\n').filter(Boolean);
    expect(entries.some((e) => /\.fntdata$/.test(e))).toBe(false);
    const presXml = await readZipPart(outPath, 'ppt/presentation.xml');
    expect(presXml).not.toContain('<p:embeddedFontLst');
  });
});
