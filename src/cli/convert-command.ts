import { runConvertPipeline } from '../convert/pipeline.js';
import { EXIT_CODES } from './exit-codes.js';
import { isBrowserError } from './errors.js';

export interface ConvertOptions {
  output?: string;
  check?: boolean;
  keep?: string;
  threshold?: string;
}

/** `html2pptx convert <input> -o <output> [--check] [--keep]` (F1 / U8) */
export async function runConvertCommand(
  input: string,
  options: ConvertOptions,
): Promise<number> {
  try {
    return await runConvertPipeline(input, options);
  } catch (err) {
    console.error(err instanceof Error ? err.message : String(err));
    if (isBrowserError(err)) {
      return EXIT_CODES.BROWSER;
    }
    return EXIT_CODES.CONVERSION;
  }
}
