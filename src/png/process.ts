import sharp from 'sharp';

/** Crop a PNG buffer to pixel bounds (async; uses Sharp). */
export async function cropPng(
  src: Buffer,
  x: number,
  y: number,
  width: number,
  height: number,
): Promise<Buffer> {
  return sharp(src).extract({ left: x, top: y, width, height }).png().toBuffer();
}

/** Nearest-neighbor upscale matching legacy pngjs capture scaling. */
export async function scalePngNearest(src: Buffer, scale: number): Promise<Buffer> {
  const meta = await sharp(src).metadata();
  const width = meta.width;
  const height = meta.height;
  if (!width || !height) {
    throw new Error('Cannot scale PNG: missing dimensions');
  }
  if (scale === 1) {
    return src;
  }
  return sharp(src)
    .resize(width * scale, height * scale, { kernel: sharp.kernel.nearest })
    .png()
    .toBuffer();
}
