/**
 * Generate templates/blank-16x9.pptx.
 *
 * python-pptx ships a PowerPoint-compatible default master/layout/theme. We use
 * it as the seed source rather than asking pptxgenjs to synthesize a minimal
 * master from scratch; PowerPoint repairs the pptxgenjs seed even though it is
 * schema-valid.
 */
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { execFile } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { promisify } from 'node:util';
import JSZip from 'jszip';

const execFileAsync = promisify(execFile);
const __dirname = path.dirname(fileURLToPath(import.meta.url));
const outDir = path.join(__dirname, '..', 'templates');
const outPath = path.join(outDir, 'blank-16x9.pptx');
const PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';

function canonicalizeRelsXml(xml) {
  let out = xml
    .replace(/<([A-Za-z0-9]+):Relationships\b[^>]*>/, `<Relationships xmlns="${PKG_REL_NS}">`)
    .replace(/<\/[A-Za-z0-9]+:Relationships>/, '</Relationships>')
    .replace(/<([A-Za-z0-9]+):Relationship\b/g, '<Relationship');
  if (!/^\s*<\?xml/.test(out)) {
    out = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n${out}`;
  }
  return out;
}

function normalizePresentationXml(xml) {
  return xml
    .replace(/<p:sldSz\b([^>]*)\btype="screen4x3"([^>]*)>/, '<p:sldSz$1type="screen16x9"$2>')
    .replace(/<p:sldSz\b([^>]*)\bcx="[^"]+"([^>]*)>/, '<p:sldSz$1cx="12192000"$2>')
    .replace(/<p:sldSz\b([^>]*)\bcy="[^"]+"([^>]*)>/, '<p:sldSz$1cy="6858000"$2>');
}

async function cleanPackage(inputPath, outputPath) {
  const src = await JSZip.loadAsync(await fs.readFile(inputPath));
  const layout1Xml = await src.files['ppt/slideLayouts/slideLayout1.xml'].async('nodebuffer');
  const blankLayoutXml = await src.files['ppt/slideLayouts/slideLayout7.xml'].async('nodebuffer');
  const fileNames = Object.keys(src.files)
    .filter((name) => !src.files[name].dir)
    .sort((a, b) => {
      if (a === '[Content_Types].xml') return -1;
      if (b === '[Content_Types].xml') return 1;
      return a < b ? -1 : a > b ? 1 : 0;
    });

  const out = new JSZip();
  for (const name of fileNames) {
    if (name === 'ppt/slideLayouts/slideLayout1.xml') {
      out.file(name, blankLayoutXml);
    } else if (name === 'ppt/slideLayouts/slideLayout7.xml') {
      out.file(name, layout1Xml);
    } else if (name === 'ppt/presentation.xml') {
      out.file(name, normalizePresentationXml(await src.files[name].async('string')));
    } else if (name.endsWith('.rels')) {
      const rels = (await src.files[name].async('string'))
        .replace(/\.\.\/slideLayouts\/slideLayout7\.xml/g, '../slideLayouts/slideLayout1.xml');
      out.file(name, canonicalizeRelsXml(rels));
    } else {
      out.file(name, await src.files[name].async('nodebuffer'));
    }
  }
  for (const name of Object.keys(out.files)) {
    if (out.files[name].dir) delete out.files[name];
  }
  await fs.writeFile(outputPath, await out.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
}

async function writePythonPptxTemplate(outputPath) {
  const script = String.raw`
from pptx import Presentation
from pptx.util import Emu
import sys

prs = Presentation()
prs.slide_width = Emu(12192000)
prs.slide_height = Emu(6858000)
prs.slides.add_slide(prs.slide_layouts[6])
prs.save(sys.argv[1])
`;
  await execFileAsync('python3', ['-c', script, outputPath]);
}

await fs.mkdir(outDir, { recursive: true });
const tmpDir = await fs.mkdtemp(path.join(os.tmpdir(), 'html2pptx-seed-'));
try {
  const rawPath = path.join(tmpDir, 'raw.pptx');
  await writePythonPptxTemplate(rawPath);
  await cleanPackage(rawPath, outPath);
} finally {
  await fs.rm(tmpDir, { recursive: true, force: true });
}
console.log(`Wrote ${outPath}`);
