import fs from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

/**
 * OOXML font embedding for PPTX output.
 *
 * The dominant remaining visual diff against a Chrome reference is a glyph-metric
 * mismatch: PowerPoint/LibreOffice substitute their own "IBM Plex Sans" (or a
 * fallback) whose advance widths differ slightly from the exact TTFs Chrome
 * measured, so every text run drifts by a sub-pixel amount ("ghosting").
 *
 * Embedding the deck's own TTFs as `ppt/fonts/fontN.fntdata` parts and wiring
 * them up via `<p:embeddedFontLst>` makes the renderer lay text out with the same
 * glyph metrics Chrome used, collapsing that drift.
 *
 * PowerPoint matches an embedded font to a run by the run's `<a:latin typeface>`
 * name, then selects the regular/bold/italic/boldItalic data slot from the run's
 * `b`/`i` attributes. The text emitter sets `b='1'` for weight >= 600, so:
 *   - non-bold "IBM Plex Sans" (Light 300 / Regular 400) -> regular slot
 *   - bold    "IBM Plex Sans" (SemiBold 600)             -> bold slot
 *   - "IBM Plex Mono"                                    -> regular slot
 */

const FONTDATA_CONTENT_TYPE = 'application/x-fontdata';
const EMBEDDED_FONT_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/font';

/** A typeface to embed, with the TTF file backing each style slot. */
export interface FontFaceSpec {
  /** Typeface name exactly as it appears in `<a:latin typeface='...'>` runs. */
  typeface: string;
  /** TTF filename (under the resolved font directory) for the regular slot. */
  regular?: string;
  /** TTF filename for the bold slot (runs with `b='1'`, i.e. weight >= 600). */
  bold?: string;
  /** TTF filename for the italic slot. */
  italic?: string;
  /** TTF filename for the bold-italic slot. */
  boldItalic?: string;
}

/**
 * The fonts that ship with the sample deck fixture. The deck renders body text in
 * IBM Plex Sans (Light/Regular) and SemiBold for emphasis, plus IBM Plex Mono for
 * eyebrows/code. Light (300) and Regular (400) both fall in the non-bold slot;
 * Regular is the dominant body weight so it backs the regular slot.
 */
export const IBM_PLEX_FONT_FACES: readonly FontFaceSpec[] = [
  {
    typeface: 'IBM Plex Sans',
    regular: 'IBMPlexSans-Regular.ttf',
    bold: 'IBMPlexSans-SemiBold.ttf',
  },
  {
    // Weight-300 runs are emitted against the NAMED light face, so it has to be
    // embedded under that name too. Without this the file travels with only
    // Regular/SemiBold and the renderer substitutes whatever "Light" the host
    // has - which is a true static Light and reads as a hairline next to the
    // variable font Chrome used, making every 300-weight heading look wrong.
    typeface: 'IBM Plex Sans Light',
    regular: 'IBMPlexSans-Light.ttf',
    bold: 'IBMPlexSans-SemiBold.ttf',
  },
  {
    typeface: 'IBM Plex Mono',
    regular: 'IBMPlexMono-Regular.ttf',
  },
];

/** Package root (two levels up from src/pptx or dist/pptx). */
const PACKAGE_ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..', '..');

/**
 * Candidate directories that hold the deck TTFs, in priority order. The fonts
 * ship with the fixture. Resolution MUST NOT depend only on the current working
 * directory: converts launched from a deck repo silently found no fonts and
 * emitted a pptx with no embedded font parts, while the identical command run
 * from this repo embedded all five — ~450KB of size and every glyph metric
 * flapping on nothing but cwd. The package-root candidate keeps embedding
 * working from any cwd; the cwd candidate stays for explicit local overrides.
 */
function fontDirCandidates(): string[] {
  const cwd = process.cwd();
  return [
    process.env.HTML2PPTX_FONT_DIR,
    path.join(cwd, 'fixtures', 'sample-deck', 'fonts'),
    path.join(PACKAGE_ROOT, 'fixtures', 'sample-deck', 'fonts'),
  ].filter((d): d is string => Boolean(d));
}

async function readFontFile(filename: string): Promise<Buffer | undefined> {
  for (const dir of fontDirCandidates()) {
    try {
      return await fs.readFile(path.join(dir, filename));
    } catch {
      // Try the next candidate directory.
    }
  }
  return undefined;
}

/** One emitted slot: a `.fntdata` part plus its relationship id and slot name. */
interface FontSlot {
  /** OOXML embedded-font slot element name: regular | bold | italic | boldItalic. */
  slot: 'regular' | 'bold' | 'italic' | 'boldItalic';
  /** Package part name, e.g. `ppt/fonts/font1.fntdata`. */
  partName: string;
  /** Relationship id used in presentation.xml.rels and `<p:font>` slot. */
  relId: string;
  /** Raw TTF bytes. */
  data: Buffer;
}

/** A typeface with all its resolved, embeddable slots. */
interface ResolvedFont {
  typeface: string;
  slots: FontSlot[];
}

/** Everything `canonicalizePackage` needs to write the font parts and patch XML. */
export interface EmbeddedFonts {
  /** New `.fntdata` parts to add to the zip (partName -> bytes). */
  parts: { partName: string; data: Buffer }[];
  /** Per-typeface slot wiring for the `<p:embeddedFontLst>` block. */
  fonts: ResolvedFont[];
}

const SLOT_ORDER = ['regular', 'bold', 'italic', 'boldItalic'] as const;

/**
 * Resolve the set of fonts to embed: the registered faces whose typeface is
 * actually referenced by the deck, with each style's TTF read from disk.
 *
 * Allocates `.fntdata` part names and relationship ids deterministically. Returns
 * `undefined` when nothing resolves (no used typefaces or no TTFs on disk) so the
 * caller can skip embedding entirely and leave the package byte-identical.
 */
export async function resolveEmbeddedFonts(
  usedTypefaces: ReadonlySet<string>,
  faces: readonly FontFaceSpec[],
  startRelNum: number,
): Promise<EmbeddedFonts | undefined> {
  const parts: { partName: string; data: Buffer }[] = [];
  const fonts: ResolvedFont[] = [];
  let fontPartNum = 1;
  let relNum = startRelNum;

  for (const face of faces) {
    if (!usedTypefaces.has(face.typeface)) continue;

    const slots: FontSlot[] = [];
    for (const slot of SLOT_ORDER) {
      const filename = face[slot];
      if (!filename) continue;
      const data = await readFontFile(filename);
      if (!data) continue;

      const partName = `ppt/fonts/font${fontPartNum}.fntdata`;
      const relId = `rId${relNum}`;
      fontPartNum += 1;
      relNum += 1;
      slots.push({ slot, partName, relId, data });
      parts.push({ partName, data });
    }

    if (slots.length > 0) fonts.push({ typeface: face.typeface, slots });
  }

  if (fonts.length === 0) return undefined;
  return { parts, fonts };
}

/** Escape a string for use inside a single-quoted XML attribute value. */
function escapeAttr(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/'/g, '&apos;');
}

/**
 * Build the `<p:embeddedFontLst>` markup. Each `<p:embeddedFont>` carries a
 * `<p:font typeface='...'>` followed by `<p:regular>`/`<p:bold>`/... slots that
 * reference the `.fntdata` parts by relationship id. Single-quote attributes match
 * the serialization the rest of presentation.xml already uses.
 */
export function buildEmbeddedFontListXml(fonts: readonly ResolvedFont[]): string {
  const entries = fonts.map((font) => {
    const slots = font.slots
      .map((s) => `<p:${s.slot} r:id='${s.relId}' />`)
      .join('');
    return `<p:embeddedFont><p:font typeface='${escapeAttr(font.typeface)}' />${slots}</p:embeddedFont>`;
  });
  return `<p:embeddedFontLst>${entries.join('')}</p:embeddedFontLst>`;
}

/**
 * Insert the `<p:embeddedFontLst>` block into presentation.xml at its
 * schema-mandated position (CT_Presentation order: after `notesSz`, before
 * `custShowLst`/`custDataLst`/`kinsoku`/`defaultTextStyle`). Also set
 * `embedTrueTypeFonts='1'` on `<p:presentation>` so PowerPoint honors the
 * embedded data. Returns the XML unchanged if no suitable anchor is found.
 */
export function injectEmbeddedFontListXml(presentationXml: string, fontListXml: string): string {
  let xml = presentationXml;

  // Set embedTrueTypeFonts='1' on the root element if not already present.
  if (!/embedTrueTypeFonts=/.test(xml)) {
    xml = xml.replace(/<p:presentation\b([^>]*?)(\s*)>/, (full, attrs, tail) => {
      if (full.includes('embedTrueTypeFonts=')) return full;
      return `<p:presentation${attrs} embedTrueTypeFonts='1'${tail}>`;
    });
  }

  // Insert the font list immediately after the notesSz element (self-closing or
  // paired), which always precedes the optional embeddedFontLst in CT_Presentation
  // order.
  const notesSz = xml.match(/<p:notesSz\b[^>]*\/>|<p:notesSz\b[^>]*>.*?<\/p:notesSz>/s);
  if (notesSz) {
    const at = notesSz.index! + notesSz[0].length;
    return xml.slice(0, at) + fontListXml + xml.slice(at);
  }

  // Fallback: before defaultTextStyle (next element after the optional ones).
  const dts = xml.indexOf('<p:defaultTextStyle');
  if (dts >= 0) {
    return xml.slice(0, dts) + fontListXml + xml.slice(dts);
  }
  return xml;
}

/**
 * Append `<Relationship>` entries for the embedded font parts to the canonical
 * presentation.xml.rels markup. Inserts before the closing `</Relationships>`.
 */
export function addFontRelationshipsXml(relsXml: string, fonts: EmbeddedFonts): string {
  const rels = fonts.fonts
    .flatMap((font) => font.slots)
    .map(
      (slot) =>
        `<Relationship Id="${slot.relId}" Type="${EMBEDDED_FONT_REL_TYPE}" Target="fonts/${path.posix.basename(slot.partName)}" />`,
    )
    .join('');
  return relsXml.replace(/<\/Relationships>\s*$/, `${rels}</Relationships>`);
}

/**
 * Add the `.fntdata` content-type Override entries to `[Content_Types].xml`.
 * Uses per-part Overrides (not a `fntdata` Default) so canonicalizeContentTypesXml
 * cannot strip them and the parts stay declared exactly as PowerPoint expects.
 */
export function addFontContentTypesXml(contentTypesXml: string, fonts: EmbeddedFonts): string {
  const overrides = fonts.parts
    .map(
      (p) => `<Override PartName="/${p.partName}" ContentType="${FONTDATA_CONTENT_TYPE}" />`,
    )
    .join('');
  return contentTypesXml.replace(/<\/Types>\s*$/, `${overrides}</Types>`);
}

/**
 * Collect the distinct `<a:latin typeface='...'>` (and `<a:cs>`/`<a:ea>`) names
 * referenced across the supplied slide XML strings. Drives which registered fonts
 * are worth embedding — embedding an unused typeface would only bloat the package.
 */
export function collectUsedTypefaces(slideXmls: readonly string[]): Set<string> {
  const used = new Set<string>();
  const re = /typeface=(?:'([^']*)'|"([^"]*)")/g;
  for (const xml of slideXmls) {
    let m: RegExpExecArray | null;
    while ((m = re.exec(xml)) !== null) {
      const name = m[1] ?? m[2];
      if (name) used.add(name);
    }
  }
  return used;
}

export { FONTDATA_CONTENT_TYPE, EMBEDDED_FONT_REL_TYPE };
