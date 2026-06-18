import fs from 'node:fs/promises';
import path from 'node:path';
import * as cheerio from 'cheerio';
import { parse, walk, type CssNode } from 'css-tree';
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

interface CssAssetExtract {
  urls: string[];
  imports: string[];
}

type CssParseContext = 'stylesheet' | 'declarationList';

/** Extract local asset paths from CSS url(...) and @import rules. */
function extractCssAssetRefs(css: string, context: CssParseContext = 'stylesheet'): string[] {
  const { urls, imports } = extractCssAssetRefsDetailed(css, context);
  return [...urls, ...imports];
}

/** Parse CSS with css-tree; fall back to regex when parsing fails. */
function extractCssAssetRefsDetailed(
  css: string,
  context: CssParseContext = 'stylesheet',
): CssAssetExtract {
  const urls: string[] = [];
  const imports: string[] = [];

  try {
    const ast = parse(css, { context, parseAtrulePrelude: true, parseValue: true });

    walk(ast, function (this: { atrule?: { name: string } | null }, node: CssNode) {
      if (node.type === 'Url' && node.value) {
        const val = node.value.trim();
        if (val && !isExternalAssetRef(val)) {
          if (this.atrule?.name === 'import') {
            imports.push(val);
          } else {
            urls.push(val);
          }
        }
      }

      if (node.type === 'Atrule' && node.name === 'import' && node.prelude) {
        walk(node.prelude, (child: CssNode) => {
          if (child.type === 'String' && child.value) {
            const val = child.value.trim();
            if (val && !isExternalAssetRef(val)) {
              imports.push(val);
            }
          }
        });
      }
    });
  } catch {
    return extractCssAssetRefsRegex(css);
  }

  return { urls, imports };
}

function extractCssAssetRefsRegex(css: string): CssAssetExtract {
  const urls: string[] = [];
  const imports: string[] = [];

  const urlRe = /url\s*\(\s*(?:'([^']*)'|"([^"]*)"|([^'")]+))\s*\)/gi;
  for (const match of css.matchAll(urlRe)) {
    const val = (match[1] ?? match[2] ?? match[3] ?? '').trim();
    if (val && !isExternalAssetRef(val)) {
      urls.push(val);
    }
  }

  const importRe =
    /@import\s+(?:url\s*\(\s*(?:'([^']*)'|"([^"]*)"|([^'")]+))\s*\)|['"]([^'"]+)['"])/gi;
  for (const match of css.matchAll(importRe)) {
    const val = (match[1] ?? match[2] ?? match[3] ?? match[4] ?? '').trim();
    if (val && !isExternalAssetRef(val)) {
      imports.push(val);
    }
  }

  return { urls, imports };
}

function assertRefWithinInputRoot(ref: string, inputRoot: string): void {
  if (path.isAbsolute(ref)) {
    throw new DeckContractError(
      `Deck contract violation: asset reference must be relative: "${ref}"`,
    );
  }

  const normalized = path.normalize(ref);
  if (normalized.startsWith('..') || normalized.includes(`${path.sep}..`)) {
    throw new DeckContractError(
      `Deck contract violation: asset reference escapes deck directory: "${ref}"`,
    );
  }

  const resolved = path.resolve(inputRoot, ref);
  const relative = path.relative(inputRoot, resolved);
  if (relative.startsWith('..') || path.isAbsolute(relative)) {
    throw new DeckContractError(
      `Deck contract violation: asset reference escapes deck directory: "${ref}"`,
    );
  }
}

function resolveRefFromBaseDir(ref: string, baseDir: string, inputRoot: string): string {
  return path.relative(inputRoot, path.resolve(baseDir, ref));
}

async function collectLinkedStylesheetRefs(
  stylesheetRelPath: string,
  inputRoot: string,
  visited: Set<string>,
): Promise<string[]> {
  assertRefWithinInputRoot(stylesheetRelPath, inputRoot);

  const cssAbsolute = path.resolve(inputRoot, stylesheetRelPath);
  let cssCanonical: string;
  try {
    cssCanonical = await fs.realpath(cssAbsolute);
  } catch {
    throw new DeckContractError(
      `Deck contract violation: broken asset reference "${stylesheetRelPath}"`,
    );
  }

  if (visited.has(cssCanonical)) {
    return [];
  }
  visited.add(cssCanonical);

  const cssDir = path.dirname(cssCanonical);
  const cssContent = await fs.readFile(cssCanonical, 'utf8');
  const { urls, imports } = extractCssAssetRefsDetailed(cssContent);

  const refs: string[] = [];
  for (const rawRef of urls) {
    refs.push(resolveRefFromBaseDir(rawRef, cssDir, inputRoot));
  }

  for (const importRef of imports) {
    const importRelPath = resolveRefFromBaseDir(importRef, cssDir, inputRoot);
    refs.push(importRelPath);
    refs.push(...(await collectLinkedStylesheetRefs(importRelPath, inputRoot, visited)));
  }

  return refs;
}

async function validateSingleAssetRef(ref: string, inputRoot: string): Promise<void> {
  assertRefWithinInputRoot(ref, inputRoot);

  const assetPath = path.resolve(inputRoot, ref);
  let canonicalAsset: string;
  try {
    canonicalAsset = await fs.realpath(assetPath);
  } catch {
    throw new DeckContractError(`Deck contract violation: broken asset reference "${ref}"`);
  }

  const relative = path.relative(inputRoot, canonicalAsset);
  if (relative.startsWith('..') || path.isAbsolute(relative)) {
    throw new DeckContractError(
      `Deck contract violation: asset reference escapes deck directory: "${ref}"`,
    );
  }
}

async function validateAssetRefs($: cheerio.CheerioAPI, inputDir: string): Promise<void> {
  const refs: string[] = [];
  const stylesheetHrefs: string[] = [];

  $('link[href]').each((_, el) => {
    const href = $(el).attr('href');
    if (!href || isExternalAssetRef(href)) {
      return;
    }
    const rel = ($(el).attr('rel') ?? '').toLowerCase().split(/\s+/);
    if (rel.includes('stylesheet')) {
      stylesheetHrefs.push(href);
    } else {
      refs.push(href);
    }
  });

  $('script[src], img[src]').each((_, el) => {
    const val = $(el).attr('src');
    if (val && !isExternalAssetRef(val)) {
      refs.push(val);
    }
  });

  $('[style]').each((_, el) => {
    const style = $(el).attr('style');
    if (style) {
      refs.push(...extractCssAssetRefs(style, 'declarationList'));
    }
  });

  $('style').each((_, el) => {
    refs.push(...extractCssAssetRefs($(el).text()));
  });

  const inputRoot = await fs.realpath(path.resolve(inputDir));
  const visitedStylesheets = new Set<string>();

  for (const href of stylesheetHrefs) {
    refs.push(...(await collectLinkedStylesheetRefs(href, inputRoot, visitedStylesheets)));
  }

  for (const ref of refs) {
    await validateSingleAssetRef(ref, inputRoot);
  }
}
