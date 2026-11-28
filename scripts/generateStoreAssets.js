const fs = require('fs');
const path = require('path');
const zlib = require('zlib');

/**
 * Pure Node.js PNG & ICO Generator for Microsoft Store AppX Assets
 * Generates:
 * - build/icon.png (256x256)
 * - build/icon.ico (256x256 embedded PNG ICO)
 * - build/appx/StoreLogo.png (50x50)
 * - build/appx/Square44x44Logo.png (44x44)
 * - build/appx/Square150x150Logo.png (150x150)
 * - build/appx/Wide310x150Logo.png (310x150)
 */

function crc32(buf) {
  let c = -1;
  for (let i = 0; i < buf.length; i++) {
    c = (c >>> 8) ^ crcTable[(c ^ buf[i]) & 0xff];
  }
  return (c ^ -1) >>> 0;
}

const crcTable = new Uint32Array(256);
for (let n = 0; n < 256; n++) {
  let c = n;
  for (let k = 0; k < 8; k++) {
    c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  }
  crcTable[n] = c >>> 0;
}

function makeChunk(type, data) {
  const len = Buffer.alloc(4);
  len.writeUInt32BE(data.length, 0);
  const typeBuf = Buffer.from(type, 'ascii');
  const crcBuf = Buffer.alloc(4);
  const combined = Buffer.concat([typeBuf, data]);
  crcBuf.writeUInt32BE(crc32(combined), 0);
  return Buffer.concat([len, typeBuf, data, crcBuf]);
}

function createBrandPng(width, height) {
  const rawData = Buffer.alloc(height * (1 + width * 4));
  const cx = width / 2;
  const cy = height / 2;
  const radius = Math.min(width, height) * 0.34;

  for (let y = 0; y < height; y++) {
    const rowStart = y * (1 + width * 4);
    rawData[rowStart] = 0; // filter type 0
    for (let x = 0; x < width; x++) {
      const idx = rowStart + 1 + x * 4;
      // Rich gradient dark-navy / royal-blue / purple brand tile
      const nx = x / width;
      const ny = y / height;

      let r = Math.round(22 + 45 * nx + 20 * ny);
      let g = Math.round(35 + 85 * (1 - ny));
      let b = Math.round(145 + 95 * nx);

      // Draw central shield emblem in crisp white/cyan
      const dx = Math.abs(x - cx);
      const dy = y - cy;
      const inShield =
        dy >= -radius * 0.85 &&
        dy <= radius * 0.95 &&
        dx <= radius * 0.78 * (1 - Math.max(0, (dy + radius * 0.2) / (radius * 1.45)));

      if (inShield) {
        const innerBorder =
          dy >= -radius * 0.65 &&
          dy <= radius * 0.75 &&
          dx <= radius * 0.58 * (1 - Math.max(0, (dy + radius * 0.2) / (radius * 1.25)));

        if (!innerBorder) {
          r = 248;
          g = 250;
          b = 252;
        } else {
          r = 16;
          g = 185;
          b = 129; // Emerald privacy core
        }
      }

      rawData[idx] = Math.min(255, r);
      rawData[idx + 1] = Math.min(255, g);
      rawData[idx + 2] = Math.min(255, b);
      rawData[idx + 3] = 255;
    }
  }

  const signature = Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]);
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(width, 0);
  ihdr.writeUInt32BE(height, 4);
  ihdr[8] = 8; // bit depth
  ihdr[9] = 6; // RGBA
  ihdr[10] = 0;
  ihdr[11] = 0;
  ihdr[12] = 0;

  const idat = zlib.deflateSync(rawData);
  return Buffer.concat([
    signature,
    makeChunk('IHDR', ihdr),
    makeChunk('IDAT', idat),
    makeChunk('IEND', Buffer.alloc(0))
  ]);
}

function createIcoFromPng(pngBuf) {
  const header = Buffer.alloc(6);
  header.writeUInt16LE(0, 0); // Reserved
  header.writeUInt16LE(1, 2); // ICO type
  header.writeUInt16LE(1, 4); // 1 image

  const dir = Buffer.alloc(16);
  dir[0] = 0; // 256 width
  dir[1] = 0; // 256 height
  dir[2] = 0;
  dir[3] = 0;
  dir.writeUInt16LE(1, 4); // color planes
  dir.writeUInt16LE(32, 6); // bpp
  dir.writeUInt32LE(pngBuf.length, 8);
  dir.writeUInt32LE(22, 12); // offset (6 + 16)

  return Buffer.concat([header, dir, pngBuf]);
}

const buildDir = path.join(__dirname, '..', 'build');
const appxDir = path.join(buildDir, 'appx');
fs.mkdirSync(appxDir, { recursive: true });

const icon256 = createBrandPng(256, 256);
fs.writeFileSync(path.join(buildDir, 'icon.png'), icon256);
fs.writeFileSync(path.join(buildDir, 'icon.ico'), createIcoFromPng(icon256));

fs.writeFileSync(path.join(appxDir, 'StoreLogo.png'), createBrandPng(50, 50));
fs.writeFileSync(path.join(appxDir, 'Square44x44Logo.png'), createBrandPng(44, 44));
fs.writeFileSync(path.join(appxDir, 'Square150x150Logo.png'), createBrandPng(150, 150));
fs.writeFileSync(path.join(appxDir, 'Wide310x150Logo.png'), createBrandPng(310, 150));

console.log('Generated all Microsoft Store AppX visual assets and 256x256 ICO!');
