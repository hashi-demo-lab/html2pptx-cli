import { describe, it, expect } from 'vitest';
import { execFileSync } from 'node:child_process';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../..');
const cli = path.join(root, 'bin/html2pptx');

function run(args: string[]): { stdout: string; stderr: string; status: number | null } {
  try {
    const stdout = execFileSync(cli, args, { encoding: 'utf8', cwd: root });
    return { stdout, stderr: '', status: 0 };
  } catch (err: unknown) {
    const e = err as { stdout?: string; stderr?: string; status?: number };
    return { stdout: e.stdout ?? '', stderr: e.stderr ?? '', status: e.status ?? 1 };
  }
}

describe('CLI help', () => {
  it('prints usage with convert and diff subcommands', () => {
    const { stdout, status } = run(['--help']);
    expect(status).toBe(0);
    expect(stdout).toContain('convert');
    expect(stdout).toContain('diff');
  });

  it('convert --help shows --output, --check, --keep', () => {
    const { stdout, status } = run(['convert', '--help']);
    expect(status).toBe(0);
    expect(stdout).toContain('--output');
    expect(stdout).toContain('--check');
    expect(stdout).toContain('--keep');
  });

  it('invoking with no subcommand prints help and exits non-zero', () => {
    const { stdout, status } = run([]);
    expect(status).not.toBe(0);
    expect(stdout).toContain('convert');
  });
});
