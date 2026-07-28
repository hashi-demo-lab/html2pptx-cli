import fs from 'node:fs/promises';
import path from 'node:path';
import * as cheerio from 'cheerio';
import { parse, walk, type CssNode } from 'css-tree';
import sanitizeHtml from 'sanitize-html';
import { STAGE_HEIGHT_PX, STAGE_WIDTH_PX } from '../coords.js';

export interface DeckContractResult {
  htmlPath: string;
  inputDir: string;
  slideCount: number;
  slideNames: string[];
  /** Sanitized copy of the deck HTML used for browser load (same directory as source for relative assets). */
  sanitizedHtmlPath?: string;
}

export class DeckContractError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'DeckContractError';
  }
}

export interface DeckContractOptions {
  /** When true, permit https/http asset references (e.g. web fonts). */
  allowNetwork?: boolean;
}

let allowRemoteAssets = false;

const DECK_ALLOWED_TAGS = [
  ...sanitizeHtml.defaults.allowedTags,
  'html',
  'head',
  'body',
  'meta',
  'link',
  'style',
  'section',
  'script',
  'button',
  // Form controls the sample deck's "Business Value" calculator depends on. The
  // calculator script bails on `if (!getElementById('in-queue')) return;`, so
  // stripping the range <input>s (and their <output> readouts) leaves every
  // .cbar bar at width 0 and every .cres result stuck at its " - " placeholder.
  // <label> keeps the calculator field rows intact (its `for` attr is already
  // allow-listed) — unwrapping it collapses each .cfield row, shifting the
  // sliders and dropping the label text.
  'input',
  'output',
  'label',
  // sanitize-html's defaults omit <img>, so every image was being stripped before
  // it reached the compositor - including data: URIs, which docs/input-contract.md
  // explicitly promises are embedded. That silently emptied ppt/media/ for every
  // deck. allowedSchemesByTag already restricts img to file: and data:.
  'img',
  'svg',
  'path',
  'g',
  'defs',
  'linearGradient',
  'radialGradient',
  'stop',
  'rect',
  'circle',
  'line',
  'polyline',
  'polygon',
  'text',
  'tspan',
  'use',
  'clipPath',
  'mask',
  'pattern',
  'image',
  'foreignObject',
  'title',
  'desc',
  'marker',
  'symbol',
  'filter',
  'feFlood',
  'feComposite',
  'feOffset',
  'feGaussianBlur',
];

const DECK_ALLOWED_ATTRIBUTES: Record<string, string[]> = {
  ...sanitizeHtml.defaults.allowedAttributes,
  '*': [
    'class',
    'id',
    'style',
    'role',
    'data-name',
    'data-*',
    'aria-*',
    'tabindex',
    'title',
    'lang',
    'xmlns',
    'xmlns:*',
    'viewBox',
    'width',
    'height',
    'fill',
    'stroke',
    'stroke-width',
    'stroke-linecap',
    'stroke-linejoin',
    'd',
    'x',
    'y',
    'x1',
    'y1',
    'x2',
    'y2',
    'cx',
    'cy',
    'r',
    'rx',
    'ry',
    'points',
    'transform',
    'opacity',
    'offset',
    'stop-color',
    'stop-opacity',
    'gradientUnits',
    'gradientTransform',
    'preserveAspectRatio',
    'href',
    'xlink:href',
    'clip-path',
    'mask',
    'filter',
    'min',
    'max',
    'step',
    'value',
    'type',
    'for',
    'colspan',
    'rowspan',
    'scope',
    'placeholder',
    'readonly',
    'disabled',
    'checked',
    'selected',
    'name',
    'content',
    'http-equiv',
    'charset',
    'rel',
    'src',
    'alt',
    'target',
  ],
  a: ['href', 'name', 'target'],
  img: ['src', 'alt', 'width', 'height'],
  link: ['rel', 'href', 'type'],
  script: [],
  input: ['type', 'id', 'value', 'min', 'max', 'step', 'placeholder', 'readonly', 'disabled', 'checked'],
  select: ['id', 'disabled'],
  option: ['value', 'selected'],
  label: ['for'],
  table: ['class', 'id', 'style'],
  th: ['scope', 'colspan', 'rowspan'],
  td: ['colspan', 'rowspan'],
};

/** Inline scripts required for deck navigation and the sample deck's calculator slide. */
export function isAllowedDeckScript(content: string): boolean {
  const text = content.trim();
  if (!text) return false;

  if (text.includes("document.getElementById('in-queue')") || text.includes("getElementById('in-queue')")) {
    return true;
  }

  if (text.includes("querySelectorAll('.slide')") && text.includes('location.hash')) {
    return true;
  }

  return false;
}

export function sanitizeDeckHtml(html: string): string {
  return sanitizeHtml(html, {
    allowedTags: DECK_ALLOWED_TAGS,
    allowedAttributes: DECK_ALLOWED_ATTRIBUTES,
    allowedSchemes: ['file'],
    allowedSchemesByTag: {
      img: ['file', 'data'],
      a: ['file'],
    },
    allowVulnerableTags: true,
    exclusiveFilter(frame) {
      if (frame.tag !== 'script') {
        return false;
      }
      return !isAllowedDeckScript(frame.text);
    },
  });
}

function isRemoteAssetRef(ref: string): boolean {
  const trimmed = ref.trim().toLowerCase();
  return (
    trimmed.startsWith('http://')
    || trimmed.startsWith('https://')
    || trimmed.startsWith('//')
    || trimmed.startsWith('javascript:')
  );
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

function assertNotRemoteRef(ref: string, context: string): void {
  if (allowRemoteAssets) return;
  if (isRemoteAssetRef(ref)) {
    throw new DeckContractError(
      `Deck contract violation: remote asset reference is not allowed (${context}): "${ref}"`,
    );
  }
}

/** Parse deck HTML and verify #stage 1280×720 with ≥1 .slide inside #stage. */
export async function validateDeckContract(
  htmlPath: string,
  options: DeckContractOptions = {},
): Promise<DeckContractResult> {
  allowRemoteAssets = options.allowNetwork === true;
  try {
    return await validateDeckContractInner(htmlPath);
  } finally {
    allowRemoteAssets = false;
  }
}

async function validateDeckContractInner(htmlPath: string): Promise<DeckContractResult> {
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
  rejectInlineEventHandlers($);

  const sanitizedHtml = sanitizeDeckHtml(html);
  // Keyed by PID: concurrent converts of the same deck previously shared one
  // sanitized path, so whichever process finished first deleted the file the
  // other was still navigating — its next slide load then died on the file
  // sandbox (net::ERR_BLOCKED_BY_CLIENT) and the stale output survived.
  const sanitizedHtmlPath = path.join(
    inputDir,
    `.html2pptx-sanitized-${process.pid}-${path.basename(resolved)}`,
  );
  await fs.writeFile(sanitizedHtmlPath, sanitizedHtml, 'utf8');

  return {
    htmlPath: resolved,
    inputDir,
    slideCount: slides.length,
    slideNames,
    sanitizedHtmlPath,
  };
}

function rejectInlineEventHandlers($: cheerio.CheerioAPI): void {
  $('*').each((_, el) => {
    const attribs = (el as { attribs?: Record<string, string> }).attribs;
    if (!attribs) return;
    for (const name of Object.keys(attribs)) {
      if (/^on/i.test(name)) {
        throw new DeckContractError(
          `Deck contract violation: inline event handler attribute is not allowed: ${name}`,
        );
      }
    }
  });
}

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
        assertNotRemoteRef(val, 'css url()');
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
            assertNotRemoteRef(val, '@import');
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
    assertNotRemoteRef(val, 'css url()');
    if (val && !isExternalAssetRef(val)) {
      urls.push(val);
    }
  }

  const importRe =
    /@import\s+(?:url\s*\(\s*(?:'([^']*)'|"([^"]*)"|([^'")]+))\s*\)|['"]([^'"]+)['"])/gi;
  for (const match of css.matchAll(importRe)) {
    const val = (match[1] ?? match[2] ?? match[3] ?? match[4] ?? '').trim();
    assertNotRemoteRef(val, '@import');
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
  assertNotRemoteRef(ref, 'asset reference');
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
    if (!href) {
      return;
    }
    assertNotRemoteRef(href, 'link[href]');
    if (isExternalAssetRef(href)) {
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
    if (!val) {
      return;
    }
    assertNotRemoteRef(val, `${el.tagName}[src]`);
    if (!isExternalAssetRef(val)) {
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
