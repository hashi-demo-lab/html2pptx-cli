import fs from 'node:fs/promises';
import path from 'node:path';
import * as cheerio from 'cheerio';
import { STAGE_HEIGHT_PX, STAGE_WIDTH_PX } from '../coords.js';

export interface DeckContractResult {
  htmlPath: string;
  inputDir: string;
  slideCount: number;
  slideNames: string[];
}

export class DeckContractError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'DeckContractError';
  }
}

/** Parse deck HTML and verify #stage 1280×720 with ≥1 .slide inside #stage. */
export async function validateDeckContract(htmlPath: string): Promise<DeckContractResult> {
  const resolved = path.resolve(htmlPath);
  const inputDir = path.dirname(resolved);

  let html: string;
  try {
    html = await fs.readFile(resolved, 'utf8');
  } catch {
    throw new DeckContractError(`Input HTML not found: ${resolved}`);
  }

  const $ = cheerio.load(html);
  const stage = $('#stage');
  if (stage.length === 0) {
    throw new DeckContractError('Deck contract violation: missing #stage element');
  }

  const inlineStyle = stage.attr('style') ?? '';
  const hasInlineDims =
    /width:\s*1280px/.test(inlineStyle) && /height:\s*720px/.test(inlineStyle);
  const htmlText = $.html();
  const hasCssDims =
    /#stage[^}]*width:\s*1280px[^}]*height:\s*720px/s.test(htmlText) ||
    /#stage[^}]*height:\s*720px[^}]*width:\s*1280px/s.test(htmlText);

  if (!hasInlineDims && !hasCssDims) {
    throw new DeckContractError(
      `Deck contract violation: #stage must be ${STAGE_WIDTH_PX}×${STAGE_HEIGHT_PX}px`,
    );
  }

  const slides = stage.find('section.slide');
  if (slides.length === 0) {
    throw new DeckContractError('Deck contract violation: no .slide sections inside #stage');
  }

  const slideNames: string[] = [];
  slides.each((_, el) => {
    slideNames.push($(el).attr('data-name') ?? '');
  });

  await validateAssetRefs($, inputDir);

  return {
    htmlPath: resolved,
    inputDir,
    slideCount: slides.length,
    slideNames,
  };
}

function isExternalAssetRef(ref: string): boolean {
  const trimmed = ref.trim();
  return trimmed.startsWith('http') || trimmed.startsWith('data:') || trimmed.startsWith('#');
}

/** Extract local asset paths from CSS url(...) and @import rules. */
function extractCssAssetRefs(css: string): string[] {
  const refs: string[] = [];

  const urlRe = /url\s*\(\s*(?:'([^']*)'|"([^"]*)"|([^'")]+))\s*\)/gi;
  for (const match of css.matchAll(urlRe)) {
    const val = (match[1] ?? match[2] ?? match[3] ?? '').trim();
    if (val && !isExternalAssetRef(val)) {
      refs.push(val);
    }
  }

  const importRe =
    /@import\s+(?:url\s*\(\s*(?:'([^']*)'|"([^"]*)"|([^'")]+))\s*\)|['"]([^'"]+)['"])/gi;
  for (const match of css.matchAll(importRe)) {
    const val = (match[1] ?? match[2] ?? match[3] ?? match[4] ?? '').trim();
    if (val && !isExternalAssetRef(val)) {
      refs.push(val);
    }
  }

  return refs;
}

async function validateSingleAssetRef(ref: string, inputRoot: string): Promise<void> {
  if (path.isAbsolute(ref)) {
    throw new DeckContractError(`Deck contract violation: asset reference must be relative: "${ref}"`);
  }
  const normalized = path.normalize(ref);
  if (normalized.startsWith('..') || normalized.includes(`${path.sep}..`)) {
    throw new DeckContractError(`Deck contract violation: asset reference escapes deck directory: "${ref}"`);
  }

  const assetPath = path.resolve(inputRoot, ref);
  let canonicalAsset: string;
  try {
    canonicalAsset = await fs.realpath(assetPath);
  } catch {
    throw new DeckContractError(`Deck contract violation: broken asset reference "${ref}"`);
  }

  const relative = path.relative(inputRoot, canonicalAsset);
  if (relative.startsWith('..') || path.isAbsolute(relative)) {
    throw new DeckContractError(`Deck contract violation: asset reference escapes deck directory: "${ref}"`);
  }
}

async function validateAssetRefs($: cheerio.CheerioAPI, inputDir: string): Promise<void> {
  const refs: string[] = [];
  $('link[href], script[src], img[src]').each((_, el) => {
    const attr = el.tagName === 'link' ? 'href' : 'src';
    const val = $(el).attr(attr);
    if (val && !isExternalAssetRef(val)) {
      refs.push(val);
    }
  });

  $('[style]').each((_, el) => {
    const style = $(el).attr('style');
    if (style) {
      refs.push(...extractCssAssetRefs(style));
    }
  });

  $('style').each((_, el) => {
    refs.push(...extractCssAssetRefs($(el).text()));
  });

  const inputRoot = await fs.realpath(path.resolve(inputDir));

  for (const ref of refs) {
    await validateSingleAssetRef(ref, inputRoot);
  }
}
