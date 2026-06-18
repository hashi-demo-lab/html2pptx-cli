#!/usr/bin/env node
import { validateFile } from '@xarsh/ooxml-validator';

const filePath = process.argv[2];
if (!filePath) {
  console.error('Usage: npm run validate:ooxml -- <file.pptx>');
  process.exit(2);
}

const result = await validateFile(filePath);
console.log(JSON.stringify(result, null, 2));
process.exit(result.ok ? 0 : 1);
