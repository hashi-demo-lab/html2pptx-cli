/**
 * One-time generator for templates/blank-16x9.pptx (U1).
 * Uses pptxgenjs (devDependency) to produce a minimal 16:9 blank deck.
 */
import fs from 'node:fs/promises';
import path from 'node:path';
import { execFile } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { promisify } from 'node:util';
import pptxgen from 'pptxgenjs';

const execFileAsync = promisify(execFile);
const __dirname = path.dirname(fileURLToPath(import.meta.url));
const outDir = path.join(__dirname, '..', 'templates');
const outPath = path.join(outDir, 'blank-16x9.pptx');

/** pptxgenjs emits notesMasterIdLst after sldIdLst; PresentationML expects it after sldMasterIdLst. */
async function fixPresentationElementOrder(pptxPath) {
  const workDir = `${pptxPath}.fix`;
  await fs.rm(workDir, { recursive: true, force: true });
  await fs.mkdir(workDir, { recursive: true });
  await execFileAsync('unzip', ['-q', pptxPath, '-d', workDir]);

  const presPath = path.join(workDir, 'ppt/presentation.xml');
  const xml = await fs.readFile(presPath, 'utf8');
  const notesMasterMatch = xml.match(/<p:notesMasterIdLst>[\s\S]*?<\/p:notesMasterIdLst>/);
  if (!notesMasterMatch) {
    await fs.rm(workDir, { recursive: true, force: true });
    return;
  }

  const notesMasterBlock = notesMasterMatch[0];
  let fixed = xml.replace(notesMasterBlock, '');
  const sldMasterMatch = fixed.match(/<p:sldMasterIdLst>[\s\S]*?<\/p:sldMasterIdLst>/);
  if (!sldMasterMatch) {
    throw new Error('sldMasterIdLst not found in presentation.xml');
  }
  fixed = fixed.replace(sldMasterMatch[0], `${sldMasterMatch[0]}${notesMasterBlock}`);
  await fs.writeFile(presPath, fixed);

  const tmpOut = path.join(workDir, 'fixed.pptx');
  await execFileAsync('zip', ['-qr', tmpOut, '.'], { cwd: workDir });
  await fs.copyFile(tmpOut, pptxPath);
  await fs.rm(workDir, { recursive: true, force: true });
}

await fs.mkdir(outDir, { recursive: true });

const pres = new pptxgen();
pres.defineLayout({ name: 'BLANK_16x9', width: 13.333, height: 7.5 });
pres.layout = 'BLANK_16x9';
pres.addSlide();
await pres.writeFile({ fileName: outPath });
await fixPresentationElementOrder(outPath);
console.log(`Wrote ${outPath}`);
