import { describe, expect, it } from 'vitest';
import { getLogger, initLogger } from '../../src/logging/logger.js';

describe('logger', () => {
  it('initializes human-readable mode by default', () => {
    const logger = initLogger();
    expect(logger).toBe(getLogger());
  });

  it('initializes JSON mode when requested', () => {
    const logger = initLogger({ jsonLogs: true });
    expect(logger).toBe(getLogger());
  });

  it('creates child loggers with correlation fields', () => {
    initLogger({ jsonLogs: true });
    const child = getLogger().child({ slide: 3, layer: 7, component: 'test' });
    expect(child.bindings()).toMatchObject({ slide: 3, layer: 7, component: 'test' });
  });
});
