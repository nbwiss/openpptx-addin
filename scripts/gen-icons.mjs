// Generates the add-in icon set as real PNGs, so the repo carries no binary
// blobs that nobody can regenerate. Run `npm run icons` after changing MARK.
import { deflateSync } from "node:zlib";
import { mkdirSync, writeFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";

const OUT = resolve(dirname(fileURLToPath(import.meta.url)), "..", "public", "assets");
const SIZES = [16, 32, 64, 80, 128, 192];

const ACCENT = [0x1f, 0x6f, 0xeb];
const INK = [0xff, 0xff, 0xff];

function crc32(buf) {
  let c,
    table = crc32.table;
  if (!table) {
    table = crc32.table = new Int32Array(256);
    for (let n = 0; n < 256; n++) {
      c = n;
      for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
      table[n] = c;
    }
  }
  c = -1;
  for (let i = 0; i < buf.length; i++) c = table[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
  return (c ^ -1) >>> 0;
}

function chunk(type, data) {
  const len = Buffer.alloc(4);
  len.writeUInt32BE(data.length);
  const body = Buffer.concat([Buffer.from(type, "latin1"), data]);
  const crc = Buffer.alloc(4);
  crc.writeUInt32BE(crc32(body));
  return Buffer.concat([len, body, crc]);
}

function png(size, rgba) {
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(size, 0);
  ihdr.writeUInt32BE(size, 4);
  ihdr[8] = 8; // bit depth
  ihdr[9] = 6; // RGBA
  const raw = Buffer.alloc(size * (size * 4 + 1));
  for (let y = 0; y < size; y++) {
    raw[y * (size * 4 + 1)] = 0; // filter: none
    rgba.copy(raw, y * (size * 4 + 1) + 1, y * size * 4, (y + 1) * size * 4);
  }
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk("IHDR", ihdr),
    chunk("IDAT", deflateSync(raw, { level: 9 })),
    chunk("IEND", Buffer.alloc(0)),
  ]);
}

/**
 * The mark: a rounded accent tile with a full-width title bar and two shorter
 * body bars — a slide, reduced until it still reads at 16px.
 */
function draw(size) {
  const px = Buffer.alloc(size * size * 4); // transparent
  const set = (x, y, [r, g, b], a = 255) => {
    if (x < 0 || y < 0 || x >= size || y >= size) return;
    const i = (y * size + x) * 4;
    // source-over onto whatever is there
    const sa = a / 255;
    const da = px[i + 3] / 255;
    const oa = sa + da * (1 - sa);
    if (oa === 0) return;
    px[i] = Math.round((r * sa + px[i] * da * (1 - sa)) / oa);
    px[i + 1] = Math.round((g * sa + px[i + 1] * da * (1 - sa)) / oa);
    px[i + 2] = Math.round((b * sa + px[i + 2] * da * (1 - sa)) / oa);
    px[i + 3] = Math.round(oa * 255);
  };

  const radius = Math.max(1, Math.round(size * 0.18));
  const inset = size >= 32 ? Math.round(size * 0.06) : 0;
  const lo = inset;
  const hi = size - 1 - inset;

  // Rounded rectangle with a cheap analytic coverage term for the corners.
  for (let y = lo; y <= hi; y++) {
    for (let x = lo; x <= hi; x++) {
      let cover = 1;
      const cx = x < lo + radius ? lo + radius : x > hi - radius ? hi - radius : x;
      const cy = y < lo + radius ? lo + radius : y > hi - radius ? hi - radius : y;
      if (cx !== x || cy !== y) {
        const d = Math.hypot(x - cx, y - cy);
        cover = Math.min(1, Math.max(0, radius + 0.5 - d));
      }
      if (cover > 0) set(x, y, ACCENT, Math.round(cover * 255));
    }
  }

  // Bars. Keep them on whole pixels so small sizes stay crisp.
  const barX = Math.round(size * 0.24);
  const barW = Math.round(size * 0.52);
  const barH = Math.max(1, Math.round(size * 0.09));
  const gap = Math.max(1, Math.round(size * 0.13));
  const top = Math.round(size * 0.3);
  const rows = [
    [barX, top, barW],
    [barX, top + gap + barH, Math.round(barW * 0.72)],
    [barX, top + 2 * (gap + barH), Math.round(barW * 0.44)],
  ];
  for (const [bx, by, bw] of rows) {
    for (let y = by; y < by + barH; y++) for (let x = bx; x < bx + bw; x++) set(x, y, INK);
  }
  return px;
}

mkdirSync(OUT, { recursive: true });
for (const size of SIZES) {
  writeFileSync(resolve(OUT, `icon-${size}.png`), png(size, draw(size)));
}
console.log(`wrote ${SIZES.length} icons to ${OUT}`);
