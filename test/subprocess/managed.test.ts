import { EventEmitter } from 'node:events';
import { describe, it, expect, vi, beforeEach } from 'vitest';

const mockSpawn = vi.fn();
const mockTreeKill = vi.fn();

vi.mock('node:child_process', () => ({
  spawn: (...args: unknown[]) => mockSpawn(...args),
}));

vi.mock('tree-kill', () => ({
  default: (...args: unknown[]) => mockTreeKill(...args),
}));

import { managedExecFile, runWithAbortTimeout } from '../../src/subprocess/managed.js';

type MockChild = EventEmitter & {
  pid: number;
  stdout: EventEmitter;
  stderr: EventEmitter;
};

function createMockChild(pid = 4242): MockChild {
  const child = new EventEmitter() as MockChild;
  child.pid = pid;
  child.stdout = new EventEmitter();
  child.stderr = new EventEmitter();
  return child;
}

describe('managedExecFile', () => {
  beforeEach(() => {
    mockSpawn.mockReset();
    mockTreeKill.mockReset();
    mockTreeKill.mockImplementation((_pid: number, _signal: string, cb?: (err?: Error) => void) => {
      cb?.();
    });
  });

  it('spawns with detached false and returns stdout on success', async () => {
    const child = createMockChild();
    mockSpawn.mockReturnValue(child);

    const promise = managedExecFile('soffice', ['--headless'], { timeoutMs: 5_000 });
    child.stdout.emit('data', Buffer.from('ok'));
    child.emit('close', 0, null);

    await expect(promise).resolves.toEqual({ stdout: 'ok', stderr: '' });
    expect(mockSpawn).toHaveBeenCalledWith(
      'soffice',
      ['--headless'],
      expect.objectContaining({ detached: false, stdio: ['ignore', 'pipe', 'pipe'] }),
    );
    expect(mockTreeKill).not.toHaveBeenCalled();
  });

  it('tree-kills the process tree on timeout', async () => {
    vi.useFakeTimers();
    const child = createMockChild(9999);
    mockSpawn.mockReturnValue(child);

    const promise = managedExecFile('gs', ['-dBATCH'], { timeoutMs: 100 });
    vi.advanceTimersByTime(100);

    await expect(promise).rejects.toMatchObject({ code: 'ETIMEDOUT' });
    expect(mockTreeKill).toHaveBeenCalledWith(9999, 'SIGKILL', expect.any(Function));
    vi.useRealTimers();
  });

  it('tree-kills the process tree when abort signal fires', async () => {
    const child = createMockChild(7777);
    mockSpawn.mockReturnValue(child);
    const controller = new AbortController();

    const promise = managedExecFile('soffice', ['--convert-to', 'pdf'], { signal: controller.signal });
    controller.abort();

    await expect(promise).rejects.toMatchObject({ code: 'ABORT_ERR' });
    expect(mockTreeKill).toHaveBeenCalledWith(7777, 'SIGKILL', expect.any(Function));
  });
});

describe('runWithAbortTimeout', () => {
  it('returns timedOut when deadline is zero', async () => {
    const outcome = await runWithAbortTimeout(async () => 'ok', 0);
    expect(outcome.timedOut).toBe(true);
    expect(outcome.value).toBeUndefined();
  });

  it('aborts the signal when the deadline elapses', async () => {
    vi.useFakeTimers();
    let capturedSignal: AbortSignal | undefined;

    const promise = runWithAbortTimeout(async (signal) => {
      capturedSignal = signal;
      return new Promise<string>(() => {});
    }, 50);

    vi.advanceTimersByTime(50);
    const outcome = await promise;

    expect(outcome.timedOut).toBe(true);
    expect(capturedSignal?.aborted).toBe(true);
    vi.useRealTimers();
  });

  it('resolves before timeout', async () => {
    const outcome = await runWithAbortTimeout(async () => 'done', 1000);
    expect(outcome.timedOut).toBe(false);
    expect(outcome.value).toBe('done');
  });
});
