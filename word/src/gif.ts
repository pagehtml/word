// The first picture of a GIF as a PNG: a file of PageHTML has PNG and JPEG, and a Word file may have GIF as well.
// GIF89a, sections 18 to 22, with its LZW (appendix F); PNG of 8 bits a channel (W3C PNG, section 11).
import { zlibSync } from 'fflate';

const LARGEST = 2 ** 26;

/** Undefined: it is no GIF, or is cut before its first picture ends. */
export function gifToPng(b: Uint8Array): Uint8Array | undefined {
  try { return convert(b); } catch { return undefined; }
}
function convert(b: Uint8Array): Uint8Array | undefined {
  if (!/^GIF8[79]a$/.test(String.fromCharCode(...b.subarray(0, 6)))) return undefined;
  const u16 = (i: number) => b[i] | (b[i + 1] << 8), W = u16(6), H = u16(8), table = (flags: number) => (flags & 0x80 ? 3 * 2 ** ((flags & 7) + 1) : 0);
  if (!W || !H || W * H > LARGEST) return undefined;
  let at = 13 + table(b[10]), clear = -1;
  const skip = () => { while (b[at]) at += b[at] + 1; at++; };
  for (; at < b.length;) {
    const kind = b[at++];
    if (kind === 0x21) { if (b[at++] === 0xf9) clear = b[at + 1] & 1 ? b[at + 4] : -1; skip(); continue; }
    if (kind !== 0x2c) return undefined;
    const x0 = u16(at), y0 = u16(at + 2), w = u16(at + 4), h = u16(at + 6), flags = b[at + 8];
    at += 9;
    const colors = flags & 0x80 ? at : 13;
    at += table(flags);
    const least = b[at++], data: Uint8Array[] = [];
    while (b[at]) { data.push(b.subarray(at + 1, at + 1 + b[at])); at += b[at] + 1; }
    if (w * h > LARGEST) return undefined;
    const dots = unpacked(data, least, w * h), rgba = new Uint8Array(W * H * 4), rows = flags & 0x40 ? [[0, 8], [4, 8], [2, 4], [1, 2]].flatMap(([from, step]) => Array.from({ length: Math.ceil(Math.max(0, h - from) / step) }, (_, k) => from + k * step)) : undefined;
    for (let i = 0; i < dots.length; i++) {
      const row = Math.floor(i / w), x = x0 + (i % w), y = y0 + (rows ? rows[row] : row), c = dots[i];
      if (c === clear || x >= W || y >= H) continue;
      rgba.set([b[colors + 3 * c], b[colors + 3 * c + 1], b[colors + 3 * c + 2], 255], 4 * (y * W + x));
    }
    return png(W, H, rgba);
  }
  return undefined;
}

/** The numbers of the colors, dot after dot. */
function unpacked(data: Uint8Array[], least: number, most: number): Uint8Array {
  const out = new Uint8Array(most), clear = 1 << least, before = new Uint16Array(4096), last = new Uint8Array(4096), length = new Uint16Array(4096);
  if (least < 2 || least > 8) throw new Error('GIF: a wrong size of code');
  for (let i = 0; i < clear; i++) { last[i] = i; length[i] = 1; }
  let n = 0, size = least + 1, next = clear + 2, had = -1, bits = 0, held = 0;
  const first = (code: number) => { while (length[code] > 1) code = before[code]; return last[code]; };
  for (const part of data) for (const byte of part) {
    held |= byte << bits; bits += 8;
    while (bits >= size) {
      const code = held & ((1 << size) - 1);
      held >>>= size; bits -= size;
      if (code === clear) { size = least + 1; next = clear + 2; had = -1; continue; }
      if (code === clear + 1 || n >= most) return out;
      if (code > next || (code === next && had < 0)) throw new Error('GIF: a code that was not made');
      if (had >= 0 && next < 4096) {
        before[next] = had; last[next] = first(code === next ? had : code); length[next] = length[had] + 1;
        if (++next === 1 << size && size < 12) size++;
      }
      const end = n + length[code];
      for (let c = code, k = end - 1; k >= n; k--, c = before[c]) if (k < most) out[k] = last[c];
      n = end; had = code;
    }
  }
  return out;
}

const CRC = Uint32Array.from({ length: 256 }, (_, n) => { for (let k = 0; k < 8; k++) n = n & 1 ? 0xedb88320 ^ (n >>> 1) : n >>> 1; return n; });
export function png(w: number, h: number, rgba: Uint8Array): Uint8Array {
  const rows = new Uint8Array(h * (w * 4 + 1));
  for (let y = 0; y < h; y++) rows.set(rgba.subarray(y * w * 4, (y + 1) * w * 4), y * (w * 4 + 1) + 1);
  const chunk = (type: string, data: Uint8Array) => {
    const out = new Uint8Array(data.length + 12), v = new DataView(out.buffer);
    v.setUint32(0, data.length); out.set([...type].map((c) => c.charCodeAt(0)), 4); out.set(data, 8);
    let crc = 0xffffffff;
    for (const x of out.subarray(4, data.length + 8)) crc = CRC[(crc ^ x) & 255] ^ (crc >>> 8);
    v.setUint32(data.length + 8, (crc ^ 0xffffffff) >>> 0);
    return out;
  };
  const head = new Uint8Array(13), v = new DataView(head.buffer);
  v.setUint32(0, w); v.setUint32(4, h); head.set([8, 6, 0, 0, 0], 8);
  const parts = [Uint8Array.of(0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a), chunk('IHDR', head), chunk('IDAT', zlibSync(rows)), chunk('IEND', new Uint8Array())];
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let at = 0;
  for (const p of parts) { out.set(p, at); at += p.length; }
  return out;
}
