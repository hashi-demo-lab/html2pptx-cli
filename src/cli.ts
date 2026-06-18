#!/usr/bin/env node
import { Command } from 'commander';
import { EXIT_CODES } from './cli/exit-codes.js';

const program = new Command();

program
  .name('html2pptx')
  .description('Convert deck-shaped HTML to editable PowerPoint')
  .version('0.1.0');

program
  .command('convert')
  .description('Convert HTML deck to PPTX')
  .argument('<input>', 'Path to deck HTML file')
  .option('-o, --output <path>', 'Output .pptx path')
  .option('--check', 'Run full-slide visual diff after conversion')
  .option('--keep <dir>', 'Keep intermediate artifacts in directory')
  .option('--threshold <ratio>', 'Max diff pixel ratio for --check', '0.01')
  .action(async (input: string, options: { output?: string; check?: boolean; keep?: string; threshold?: string }) => {
    try {
      const { runConvertCommand } = await import('./cli/convert-command.js');
      const code = await runConvertCommand(input, options);
      process.exit(code);
    } catch (err) {
      console.error(err instanceof Error ? err.message : String(err));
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
  .action(async (html: string, pptx: string, options: { threshold?: string; keep?: string }) => {
    try {
      const { runDiffCommand } = await import('./cli/diff-command.js');
      const code = await runDiffCommand(html, pptx, options);
      process.exit(code);
    } catch (err) {
      console.error(err instanceof Error ? err.message : String(err));
      process.exit(EXIT_CODES.CONVERSION);
    }
  });

if (process.argv.length <= 2) {
  program.outputHelp();
  process.exit(EXIT_CODES.CONTRACT);
}

program.parse();
