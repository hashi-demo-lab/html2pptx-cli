import { EXIT_CODES } from './exit-codes.js';

export interface ConvertOptions {
  output?: string;
  check?: boolean;
  keep?: string;
  threshold?: string;
}

/** Stub — wired in U8 */
export async function runConvertCommand(
  _input: string,
  _options: ConvertOptions,
): Promise<number> {
  console.error('convert: not yet implemented (U8)');
  return EXIT_CODES.CONVERSION;
}
