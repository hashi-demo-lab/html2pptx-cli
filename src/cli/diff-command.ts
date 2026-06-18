import { EXIT_CODES } from './exit-codes.js';

export interface DiffOptions {
  threshold?: string;
  keep?: string;
}

/** Stub — wired in U7 */
export async function runDiffCommand(
  _html: string,
  _pptx: string,
  _options: DiffOptions,
): Promise<number> {
  console.error('diff: not yet implemented (U7)');
  return EXIT_CODES.CONVERSION;
}
