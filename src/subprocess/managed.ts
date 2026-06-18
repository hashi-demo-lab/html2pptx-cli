import { spawn } from 'node:child_process';
import treeKill from 'tree-kill';

export interface ManagedExecFileOptions {
  timeoutMs?: number;
  signal?: AbortSignal;
  cwd?: string;
  env?: NodeJS.ProcessEnv;
  maxBuffer?: number;
}

export interface ManagedExecFileResult {
  stdout: string;
  stderr: string;
}

const DEFAULT_MAX_BUFFER = 1024 * 1024;

function treeKillAsync(pid: number, signal: NodeJS.Signals | 'SIGKILL' = 'SIGKILL'): Promise<void> {
  return new Promise((resolve, reject) => {
    treeKill(pid, signal, (err) => {
      if (err) reject(err);
      else resolve();
    });
  });
}

async function killProcessTree(pid: number | undefined): Promise<void> {
  if (pid === undefined || pid <= 0) return;
  try {
    await treeKillAsync(pid, 'SIGKILL');
  } catch {
    // Process may already have exited.
  }
}

/**
 * Spawn a subprocess with tree-kill on timeout or abort.
 * Uses `{ detached: false }` so child trees can be reaped on Unix and Windows.
 */
export async function managedExecFile(
  file: string,
  args: readonly string[],
  options: ManagedExecFileOptions = {},
): Promise<ManagedExecFileResult> {
  const maxBuffer = options.maxBuffer ?? DEFAULT_MAX_BUFFER;

  return new Promise((resolve, reject) => {
    const child = spawn(file, [...args], {
      detached: false,
      cwd: options.cwd,
      env: options.env,
      stdio: ['ignore', 'pipe', 'pipe'],
    });

    let stdout = '';
    let stderr = '';
    let settled = false;
    let timeoutTimer: ReturnType<typeof setTimeout> | undefined;

    const finish = (err?: Error, result?: ManagedExecFileResult): void => {
      if (settled) return;
      settled = true;
      if (timeoutTimer) clearTimeout(timeoutTimer);
      options.signal?.removeEventListener('abort', onAbort);
      if (err) reject(err);
      else resolve(result!);
    };

    const terminate = async (err: Error): Promise<void> => {
      await killProcessTree(child.pid);
      finish(err);
    };

    const onAbort = (): void => {
      if (settled) return;
      void terminate(Object.assign(new Error('Aborted'), { code: 'ABORT_ERR' }));
    };

    if (options.signal?.aborted) {
      onAbort();
      return;
    }
    options.signal?.addEventListener('abort', onAbort, { once: true });

    if (options.timeoutMs !== undefined && options.timeoutMs > 0) {
      timeoutTimer = setTimeout(() => {
        void terminate(
          Object.assign(new Error(`Command timed out after ${options.timeoutMs}ms`), { code: 'ETIMEDOUT' }),
        );
      }, options.timeoutMs);
    }

    child.stdout?.on('data', (chunk: Buffer | string) => {
      stdout += chunk.toString();
      if (stdout.length > maxBuffer) {
        void terminate(Object.assign(new Error('stdout maxBuffer exceeded'), { code: 'ERR_CHILD_PROCESS_STDIO_MAXBUFFER' }));
      }
    });

    child.stderr?.on('data', (chunk: Buffer | string) => {
      stderr += chunk.toString();
      if (stderr.length > maxBuffer) {
        void terminate(Object.assign(new Error('stderr maxBuffer exceeded'), { code: 'ERR_CHILD_PROCESS_STDIO_MAXBUFFER' }));
      }
    });

    child.on('error', (err) => {
      void terminate(err);
    });

    child.on('close', (code, signal) => {
      if (settled) return;
      if (code === 0) {
        finish(undefined, { stdout, stderr });
        return;
      }
      const detail = signal ? `signal ${signal}` : `exit code ${code}`;
      finish(Object.assign(new Error(`Command failed: ${detail}`), { code: code ?? undefined, signal: signal ?? undefined, stdout, stderr }));
    });
  });
}

/** Run async work with a deadline; aborts the signal when the deadline elapses. */
export async function runWithAbortTimeout<T>(
  fn: (signal: AbortSignal) => Promise<T>,
  timeoutMs: number,
): Promise<{ value?: T; timedOut: boolean }> {
  if (timeoutMs <= 0) {
    return { timedOut: true };
  }

  const controller = new AbortController();
  let timer: ReturnType<typeof setTimeout> | undefined;

  try {
    return await Promise.race([
      fn(controller.signal).then((value) => ({ value, timedOut: false as const })),
      new Promise<{ timedOut: true }>((resolve) => {
        timer = setTimeout(() => {
          controller.abort();
          resolve({ timedOut: true });
        }, timeoutMs);
      }),
    ]);
  } finally {
    if (timer) clearTimeout(timer);
  }
}
