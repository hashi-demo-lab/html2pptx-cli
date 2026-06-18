import { describe, expect, it, vi } from 'vitest';
import { BrowserSession } from '../../src/browser/context.js';

describe('BrowserSession tracing', () => {
  function sessionWithMockContext(): {
    session: BrowserSession;
    start: ReturnType<typeof vi.fn>;
    stop: ReturnType<typeof vi.fn>;
  } {
    const start = vi.fn().mockResolvedValue(undefined);
    const stop = vi.fn().mockResolvedValue(undefined);
    const session = new BrowserSession();
    Object.assign(session as unknown as Record<string, unknown>, {
      context: { tracing: { start, stop } },
      tracingActive: false,
    });
    return { session, start, stop };
  }

  it('starts tracing with screenshots, snapshots, and sources', async () => {
    const { session, start } = sessionWithMockContext();
    await session.startTracing();
    expect(start).toHaveBeenCalledWith({ screenshots: true, snapshots: true, sources: true });
  });

  it('persists trace.zip when stop is called with a path', async () => {
    const { session, start, stop } = sessionWithMockContext();
    await session.startTracing();
    await session.stopTracing({ path: '/tmp/slide-1/trace.zip' });
    expect(start).toHaveBeenCalledOnce();
    expect(stop).toHaveBeenCalledWith({ path: '/tmp/slide-1/trace.zip' });
  });

  it('discards tracing when stop is called without a path', async () => {
    const { session, start, stop } = sessionWithMockContext();
    await session.startTracing();
    await session.stopTracing();
    expect(start).toHaveBeenCalledOnce();
    expect(stop).toHaveBeenCalledWith();
  });

  it('restarts tracing after recycle when tracing was active', async () => {
    const start = vi.fn().mockResolvedValue(undefined);
    const stop = vi.fn().mockResolvedValue(undefined);
    const session = new BrowserSession();
    Object.assign(session as unknown as Record<string, unknown>, {
      context: { tracing: { start, stop } },
      tracingActive: false,
    });

    const launch = vi.spyOn(session, 'launch').mockImplementation(async () => {
      Object.assign(session as unknown as Record<string, unknown>, {
        context: { tracing: { start, stop } },
      });
    });
    const close = vi.spyOn(session, 'close').mockImplementation(async () => {
      Object.assign(session as unknown as Record<string, unknown>, {
        context: null,
        tracingActive: false,
      });
    });

    await session.startTracing();
    await session.recycle();

    expect(close).toHaveBeenCalledOnce();
    expect(launch).toHaveBeenCalledOnce();
    expect(start).toHaveBeenCalledTimes(2);
    expect(stop).not.toHaveBeenCalled();
  });
});
