/**
 * One-time generator for templates/blank-16x9.pptx (U1).
 * Uses pptxgenjs (devDependency) to produce a minimal 16:9 blank deck.
 */
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import pptxgen from 'pptxgenjs';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const outDir = path.join(__dirname, '..', 'templates');
const outPath = path.join(outDir, 'blank-16x9.pptx');

fs.mkdirSync(outDir, { recursive: true });

const pres = new pptxgen();
pres.defineLayout({ name: 'BLANK_16x9', width: 13.333, height: 7.5 });
pres.layout = 'BLANK_16x9';
pres.addSlide();
await pres.writeFile({ fileName: outPath });
console.log(`Wrote ${outPath}`);
