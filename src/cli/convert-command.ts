import { runConvertPipeline, type ConvertPipelineOptions } from '../convert/pipeline.js';
import { classifyError, getLogger, logError } from '../logging/logger.js';
import { EXIT_CODES } from './exit-codes.js';
import { isBrowserError, isRendererCircuitOpenError } from './errors.js';

export interface ConvertOptions {
  output?: string;
  check?: boolean;
  keep?: string;
  threshold?: string;
  allowNetwork?: boolean;
  /** Playwright browser channel (e.g. `chromium` for full Chrome headless). */
  browserChannel?: string;
  /** Proactive browser recycle every N slides (0 disables; default 10). */
  contextRecycleInterval?: number;
}

/** `html2pptx convert <input> -o <output> [--check] [--keep]` (F1 / U8) */
export async function runConvertCommand(
  input: string,
  options: ConvertOptions,
): Promise<number> {
  try {
    const pipelineOptions: ConvertPipelineOptions = {
      ...options,
      browserChannel: options.browserChannel as ConvertPipelineOptions['browserChannel'],
    };
    return await runConvertPipeline(input, pipelineOptions);
  } catch (err) {
    logError(
      getLogger(),
      classifyError(err),
      { err: err instanceof Error ? err.message : String(err) },
      'convert command failed',
    );
    if (isRendererCircuitOpenError(err) || isBrowserError(err)) {
      return EXIT_CODES.BROWSER;
    }
    return EXIT_CODES.CONVERSION;
  }
}
