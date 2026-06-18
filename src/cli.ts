#!/usr/bin/env node
import { Command } from 'commander';
import { applyGlobalCliOptions } from './cli/global-options.js';
import { EXIT_CODES } from './cli/exit-codes.js';
import { getLogger } from './logging/logger.js';

const program = new Command();

program
  .name('html2pptx')
  .description('Convert deck-shaped HTML to editable PowerPoint')
  .version('0.1.0')
  .option('--json-logs', 'Emit structured JSON logs to stdout')
  .option('--allow-network', 'Allow HTTP/HTTPS requests in the browser sandbox');

program
  .command('convert')
  .description('Convert HTML deck to PPTX')
  .argument('<input>', 'Path to deck HTML file')
  .option('-o, --output <path>', 'Output .pptx path')
  .option('--check', 'Run full-slide visual diff after conversion')
  .option('--keep <dir>', 'Keep intermediate artifacts in directory')
  .option('--threshold <ratio>', 'Max diff pixel ratio for --check', '0.01')
  .option(
    '--browser-channel <channel>',
    'Playwright browser channel (e.g. chromium for full Chrome headless)',
  )
  .option(
    '--context-recycle-interval <slides>',
    'Proactive browser recycle every N slides (0 disables)',
    '10',
  )
  .action(async (input: string, options: {
    output?: string;
    check?: boolean;
    keep?: string;
    threshold?: string;
    browserChannel?: string;
    contextRecycleInterval?: string;
  }, command) => {
    const globalOpts = command.parent?.opts() ?? {};
    applyGlobalCliOptions(globalOpts);
    try {
      const { runConvertCommand } = await import('./cli/convert-command.js');
      const recycleRaw = options.contextRecycleInterval ?? '10';
      const contextRecycleInterval = Number.parseInt(recycleRaw, 10);
      const code = await runConvertCommand(input, {
        ...options,
        allowNetwork: globalOpts.allowNetwork,
        contextRecycleInterval: Number.isNaN(contextRecycleInterval) ? undefined : contextRecycleInterval,
      });
      process.exit(code);
    } catch (err) {
      getLogger().error({ err: err instanceof Error ? err.message : String(err) }, 'convert failed');
      process.exit(EXIT_CODES.CONVERSION);
    }
  });

program
  .command('diff')
  .description('Visual diff HTML deck against PPTX export')
  .argument('<html>', 'Path to deck HTML file')
  .argument('<pptx>', 'Path to PPTX file')
  .option('--threshold <ratio>', 'Max diff pixel ratio', '0.01')
  .option('--keep <dir>', 'Keep diff artifacts in directory')
  .option(
    '--browser-channel <channel>',
    'Playwright browser channel (e.g. chromium for full Chrome headless)',
  )
  .action(async (html: string, pptx: string, options: {
    threshold?: string;
    keep?: string;
    browserChannel?: string;
  }, command) => {
    const globalOpts = command.parent?.opts() ?? {};
    applyGlobalCliOptions(globalOpts);
    try {
      const { runDiffCommand } = await import('./cli/diff-command.js');
      const code = await runDiffCommand(html, pptx, {
        ...options,
        allowNetwork: globalOpts.allowNetwork,
      });
      process.exit(code);
    } catch (err) {
      getLogger().error({ err: err instanceof Error ? err.message : String(err) }, 'diff failed');
      process.exit(EXIT_CODES.CONVERSION);
    }
  });

if (process.argv.length <= 2) {
  program.outputHelp();
  process.exit(EXIT_CODES.CONTRACT);
}

program.parse();
