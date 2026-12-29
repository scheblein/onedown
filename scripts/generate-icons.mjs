import { mkdirSync, writeFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { deflateSync } from 'node:zlib';

const OUTPUT_DIR = resolve(import.meta.dirname, '..', 'public', 'assets');
const SIZES = [16, 32, 64, 80, 128];

// CRC32 table for PNG chunks
const CRC_TABLE = new Uint32Array(256);
for (let i = 0; i < 256; i++) {
  let c = i;
  for (let k = 0; k < 8; k++) {
    c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  }
  CRC_TABLE[i] = c >>> 0;
}

function crc32(buf) {
  let crc = 0xffffffff;
  for (let i = 0; i < buf.length; i++) {
    crc = CRC_TABLE[(crc ^ buf[i]) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function makeChunk(type, data) {
  const typeBuf = Buffer.from(type, 'ascii');
  const lenBuf = Buffer.alloc(4);
  lenBuf.writeUInt32BE(data.length, 0);
  const crcInput = Buffer.concat([typeBuf, data]);
  const crcBuf = Buffer.alloc(4);
  crcBuf.writeUInt32BE(crc32(crcInput), 0);
  return Buffer.concat([lenBuf, crcInput, crcBuf]);
}

function encodePng(width, height, rgba) {
  const signature = Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]);
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(width, 0);
  ihdr.writeUInt32BE(height, 4);
  ihdr[8] = 8; // bit depth
  ihdr[9] = 6; // color type RGBA
  ihdr[10] = 0; // compression
  ihdr[11] = 0; // filter
  ihdr[12] = 0; // interlace

  const stride = width * 4;
  const raw = Buffer.alloc((stride + 1) * height);
  for (let y = 0; y < height; y++) {
    const rowStart = y * (stride + 1);
    raw[rowStart] = 0; // filter type None
    rgba.copy(raw, rowStart + 1, y * stride, y * stride + stride);
  }

  const idat = deflateSync(raw, { level: 9 });
  return Buffer.concat([
    signature,
    makeChunk('IHDR', ihdr),
    makeChunk('IDAT', idat),
    makeChunk('IEND', Buffer.alloc(0)),
  ]);
}

function distToSegment(px, py, x1, y1, x2, y2) {
  const dx = x2 - x1;
  const dy = y2 - y1;
  const lenSq = dx * dx + dy * dy;
  if (lenSq === 0) return Math.hypot(px - x1, py - y1);
  let t = ((px - x1) * dx + (py - y1) * dy) / lenSq;
  t = Math.max(0, Math.min(1, t));
  return Math.hypot(px - (x1 + t * dx), py - (y1 + t * dy));
}

function signedRoundedRect(px, py, cx, cy, hw, hh, r) {
  const qx = Math.abs(px - cx) - hw + r;
  const qy = Math.abs(py - cy) - hh + r;
  return (
    Math.hypot(Math.max(qx, 0), Math.max(qy, 0)) +
    Math.min(Math.max(qx, qy), 0) -
    r
  );
}

function clamp01(v) {
  return v < 0 ? 0 : v > 1 ? 1 : v;
}

function renderIcon(size) {
  const rgba = Buffer.alloc(size * size * 4);
  const scale = size; // normalized coordinates [0, 1]
  const radius = 0.2;
  const pad = 0.04;
  const hw = 0.5 - pad;
  const hh = 0.5 - pad;

  // Stroke half-width for M and down-arrow, slightly thicker at 16px for crispness
  const stroke = size <= 16 ? 0.056 : 0.046;
  const aa = 1.0 / scale;

  // Glyph geometry in normalized [0, 1] space: "M" on left, downward arrow on right
  const segments = [
    // M letter
    [0.19, 0.69, 0.19, 0.31],
    [0.19, 0.31, 0.35, 0.54],
    [0.35, 0.54, 0.51, 0.31],
    [0.51, 0.31, 0.51, 0.69],
    // Down arrow shaft
    [0.73, 0.31, 0.73, 0.67],
    // Down arrow head
    [0.61, 0.54, 0.73, 0.68],
    [0.85, 0.54, 0.73, 0.68],
  ];

  // Super-sample 4x4 for crisp anti-aliasing at every size
  const samples = 4;
  for (let y = 0; y < size; y++) {
    for (let x = 0; x < size; x++) {
      let sumR = 0;
      let sumG = 0;
      let sumB = 0;
      let sumA = 0;

      for (let sy = 0; sy < samples; sy++) {
        for (let sx = 0; sx < samples; sx++) {
          const u = (x + (sx + 0.5) / samples) / scale;
          const v = (y + (sy + 0.5) / samples) / scale;

          const bgD = signedRoundedRect(u, v, 0.5, 0.5, hw, hh, radius);
          const bgAlpha = clamp01(0.5 - bgD / aa);
          if (bgAlpha <= 0) continue;

          // Subtle top-left to bottom-right OneNote purple gradient (#8A24C2 -> #63128F)
          const t = clamp01((u + v) * 0.5);
          let r = 138 * (1 - t) + 99 * t;
          let g = 36 * (1 - t) + 18 * t;
          let b = 194 * (1 - t) + 143 * t;

          // Subtle inner highlight border near top edge
          if (bgD > -0.025 && bgD < -0.006 && v < 0.45) {
            const sheen = (1 - v / 0.45) * 0.14;
            r = r + (255 - r) * sheen;
            g = g + (255 - g) * sheen;
            b = b + (255 - b) * sheen;
          }

          // White glyph
          let minD = Infinity;
          for (const [x1, y1, x2, y2] of segments) {
            const d = distToSegment(u, v, x1, y1, x2, y2);
            if (d < minD) minD = d;
          }
          const fgAlpha = clamp01(0.5 - (minD - stroke) / (aa * 0.9));

          r = r * (1 - fgAlpha) + 255 * fgAlpha;
          g = g * (1 - fgAlpha) + 255 * fgAlpha;
          b = b * (1 - fgAlpha) + 255 * fgAlpha;

          sumR += r * bgAlpha;
          sumG += g * bgAlpha;
          sumB += b * bgAlpha;
          sumA += bgAlpha;
        }
      }

      const idx = (y * size + x) * 4;
      const denom = samples * samples;
      const a = sumA / denom;
      if (sumA > 0) {
        rgba[idx] = Math.round(sumR / sumA);
        rgba[idx + 1] = Math.round(sumG / sumA);
        rgba[idx + 2] = Math.round(sumB / sumA);
      }
      rgba[idx + 3] = Math.round(a * 255);
    }
  }

  return encodePng(size, size, rgba);
}

mkdirSync(OUTPUT_DIR, { recursive: true });
for (const size of SIZES) {
  const outPath = resolve(OUTPUT_DIR, `icon-${size}.png`);
  mkdirSync(dirname(outPath), { recursive: true });
  const png = renderIcon(size);
  writeFileSync(outPath, png);
  console.log(`Generated ${outPath} (${png.length} bytes)`);
}
