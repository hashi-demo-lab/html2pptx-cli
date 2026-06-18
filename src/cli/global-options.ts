import { initLogger } from '../logging/logger.js';

export interface GlobalCliOptions {
  jsonLogs?: boolean;
  allowNetwork?: boolean;
}

/** Apply global CLI flags before running a subcommand. */
export function applyGlobalCliOptions(options: GlobalCliOptions): void {
  initLogger({ jsonLogs: options.jsonLogs });
}
