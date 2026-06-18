import { describe, it, expect, beforeEach, afterEach } from 'vitest';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { A, NoNamespace, P, XAttribute, XElement } from 'openxmlsdkts';
import {
  buildLayerDiffCacheKey,
  getCachedLayerDiffRender,
  isLayerDiffCacheEnabled,
  normalizeBoundsForCache,
  putCachedLayerDiffRender,
  resolveLayerDiffCacheDir,
  serializeFragmentForCache,
} from '../../src/cache/layer-diff-cache.js';

function sampleFragment(color: string): XElement {
  return new XElement(
    P.sp,
    new XElement(
      P.spPr,
      new XElement(
        A.solidFill,
        new XElement(A.srgbClr, new XAttribute(NoNamespace.val, color)),
      ),
    ),
  );
}

describe('layer diff cache keys', () => {
  const bounds = { x: 10.4, y: 20.6, width: 100.2, height: 50.8 };

  it('normalizes bounds with rounding before hashing', () => {
    expect(normalizeBoundsForCache(bounds)).toEqual({
      x: 10,
      y: 21,
      width: 100,
      height: 51,
    });
  });

  it('produces stable keys for identical fragment and bounds', () => {
    const fragment = sampleFragment('FF0000');
    const a = buildLayerDiffCacheKey(fragment, bounds);
    const b = buildLayerDiffCacheKey(fragment, bounds);
    expect(a).toBe(b);
    expect(a).toMatch(/^layer-diff\/[a-f0-9]{64}$/);
  });

  it('changes key when bounds change', () => {
    const fragment = sampleFragment('FF0000');
    const a = buildLayerDiffCacheKey(fragment, bounds);
    const b = buildLayerDiffCacheKey(fragment, { ...bounds, width: 101 });
    expect(a).not.toBe(b);
  });

  it('changes key when fragment XML changes', () => {
    const a = buildLayerDiffCacheKey(sampleFragment('FF0000'), bounds);
    const b = buildLayerDiffCacheKey(sampleFragment('00FF00'), bounds);
    expect(a).not.toBe(b);
  });

  it('serializes multi-fragment arrays in order', () => {
    const first = sampleFragment('111111');
    const second = sampleFragment('222222');
    const combined = serializeFragmentForCache([first, second]);
    expect(combined).toContain(first.toString());
    expect(combined.indexOf(first.toString())).toBeLessThan(combined.indexOf(second.toString()));
  });
});

describe('layer diff cache storage', () => {
  let cacheDir: string;
  const originalCacheDirEnv = process.env.HTML2PPTX_CACHE_DIR;
  const originalDisableEnv = process.env.HTML2PPTX_LAYER_DIFF_CACHE;

  beforeEach(async () => {
    cacheDir = await fs.mkdtemp(path.join(os.tmpdir(), 'html2pptx-cache-test-'));
    process.env.HTML2PPTX_CACHE_DIR = cacheDir;
  });

  afterEach(async () => {
    if (originalCacheDirEnv === undefined) {
      delete process.env.HTML2PPTX_CACHE_DIR;
    } else {
      process.env.HTML2PPTX_CACHE_DIR = originalCacheDirEnv;
    }
    if (originalDisableEnv === undefined) {
      delete process.env.HTML2PPTX_LAYER_DIFF_CACHE;
    } else {
      process.env.HTML2PPTX_LAYER_DIFF_CACHE = originalDisableEnv;
    }
    await fs.rm(cacheDir, { recursive: true, force: true });
  });

  it('resolves cache dir from HTML2PPTX_CACHE_DIR', () => {
    expect(resolveLayerDiffCacheDir()).toBe(cacheDir);
  });

  it('stores and retrieves cropped PNG bytes by key', async () => {
    const key = buildLayerDiffCacheKey(sampleFragment('ABCDEF'), { x: 0, y: 0, width: 10, height: 10 });
    const payload = Buffer.from('fake-png-bytes');

    expect(await getCachedLayerDiffRender(cacheDir, key)).toBeNull();
    await putCachedLayerDiffRender(cacheDir, key, payload);
    expect(await getCachedLayerDiffRender(cacheDir, key)).toEqual(payload);
  });

  it('respects HTML2PPTX_LAYER_DIFF_CACHE disable flag', () => {
    process.env.HTML2PPTX_LAYER_DIFF_CACHE = 'false';
    expect(isLayerDiffCacheEnabled()).toBe(false);
    process.env.HTML2PPTX_LAYER_DIFF_CACHE = '0';
    expect(isLayerDiffCacheEnabled()).toBe(false);
    delete process.env.HTML2PPTX_LAYER_DIFF_CACHE;
    expect(isLayerDiffCacheEnabled()).toBe(true);
  });
});
