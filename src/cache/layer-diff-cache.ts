import { createHash } from 'node:crypto';
import path from 'node:path';
import type { XElement } from 'openxmlsdkts';
import cacache from 'cacache';
import type { LayerBounds } from '../compositor/layer.js';

/** Bump when throwaway-slide or pptx-to-png output semantics change. */
export const LAYER_DIFF_CACHE_VERSION = '1';

const CACHE_DIR_ENV = 'HTML2PPTX_CACHE_DIR';
const CACHE_DISABLE_ENV = 'HTML2PPTX_LAYER_DIFF_CACHE';
const DEFAULT_PROJECT_CACHE = '.html2pptx-cache';

/** Serialize native fragment XML for stable cache keys. */
export function serializeFragmentForCache(fragment: XElement | XElement[]): string {
  const fragments = Array.isArray(fragment) ? fragment : [fragment];
  return fragments.map((item) => item.toString()).join('\n');
}

/** Round bounds the same way cropPngToBounds does before hashing. */
export function normalizeBoundsForCache(bounds: LayerBounds): LayerBounds {
  return {
    x: Math.max(0, Math.round(bounds.x)),
    y: Math.max(0, Math.round(bounds.y)),
    width: Math.max(0, Math.round(bounds.width)),
    height: Math.max(0, Math.round(bounds.height)),
  };
}

/**
 * Content-addressable cache key: sha256(version + fragment XML + normalized bounds).
 */
export function buildLayerDiffCacheKey(fragment: XElement | XElement[], bounds: LayerBounds): string {
  const normalized = normalizeBoundsForCache(bounds);
  const payload = [
    LAYER_DIFF_CACHE_VERSION,
    serializeFragmentForCache(fragment),
    `${normalized.x},${normalized.y},${normalized.width},${normalized.height}`,
  ].join('\0');

  const digest = createHash('sha256').update(payload).digest('hex');
  return `layer-diff/${digest}`;
}

export function isLayerDiffCacheEnabled(): boolean {
  const flag = process.env[CACHE_DISABLE_ENV]?.trim().toLowerCase();
  return flag !== '0' && flag !== 'false' && flag !== 'off';
}

/**
 * Resolve cache root: `HTML2PPTX_CACHE_DIR` env override, else `.html2pptx-cache` in cwd.
 */
export function resolveLayerDiffCacheDir(cwd = process.cwd()): string {
  const fromEnv = process.env[CACHE_DIR_ENV]?.trim();
  if (fromEnv) {
    return path.resolve(fromEnv);
  }

  return path.join(cwd, DEFAULT_PROJECT_CACHE);
}

export async function getCachedLayerDiffRender(cacheDir: string, key: string): Promise<Buffer | null> {
  try {
    const entry = await cacache.get(cacheDir, key);
    return entry?.data ?? null;
  } catch (err) {
    if ((err as NodeJS.ErrnoException).code === 'ENOENT') {
      return null;
    }
    throw err;
  }
}

export async function putCachedLayerDiffRender(cacheDir: string, key: string, data: Buffer): Promise<void> {
  await cacache.put(cacheDir, key, data, {
    metadata: { version: LAYER_DIFF_CACHE_VERSION },
  });
}
