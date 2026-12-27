// WOFF2 → plain sfnt (W3C WOFF File Format 2.0), so HarfBuzz reads the font a file embeds
// as woff2. The tables are one Brotli stream; glyf and loca may come transformed
// (§5.1, rebuilt here), and hmtx too (§5.4). Brotli is the host's: node has it in zlib, the
// app brings a decoder. The file's own renderer has none, so the writer embeds woff or
// sfnt.

let brotli: ((data: Uint8Array) => Uint8Array) | null = null;

/** The Brotli decoder WOFF2 needs. Until one is given, a WOFF2 font cannot be read. */
export function setBrotliDecoder(decode: (data: Uint8Array) => Uint8Array): void {
  brotli = decode;
}

export const hasBrotliDecoder = () => brotli !== null;

const KNOWN_TAGS = [
  'cmap', 'head', 'hhea', 'hmtx', 'maxp', 'name', 'OS/2', 'post', 'cvt ', 'fpgm', 'glyf', 'loca', 'prep', 'CFF ', 'VORG', 'EBDT',
  'EBLC', 'gasp', 'hdmx', 'kern', 'LTSH', 'PCLT', 'VDMX', 'vhea', 'vmtx', 'BASE', 'GDEF', 'GPOS', 'GSUB', 'EBSC', 'JSTF', 'MATH',
  'CBDT', 'CBLC', 'COLR', 'CPAL', 'SVG ', 'sbix', 'acnt', 'avar', 'bdat', 'bloc', 'bsln', 'cvar', 'fdsc', 'feat', 'fmtx', 'fvar',
  'gvar', 'hsty', 'just', 'lcar', 'mort', 'morx', 'opbd', 'prop', 'trak', 'Zapf', 'Silf', 'Glat', 'Gloc', 'Feat', 'Sill',
];
const tagNum = (t: string) => ((t.charCodeAt(0) << 24) | (t.charCodeAt(1) << 16) | (t.charCodeAt(2) << 8) | t.charCodeAt(3)) >>> 0;
const GLYF = tagNum('glyf'), LOCA = tagNum('loca'), HMTX = tagNum('hmtx'), HEAD = tagNum('head'), HHEA = tagNum('hhea'), MAXP = tagNum('maxp');

class Reader {
  pos = 0;
  readonly v: DataView;
  constructor(readonly b: Uint8Array, start = 0, end = b.length) {
    this.v = new DataView(b.buffer, b.byteOffset + start, end - start);
  }
  u8() { return this.v.getUint8(this.pos++); }
  u16() { const x = this.v.getUint16(this.pos); this.pos += 2; return x; }
  i16() { const x = this.v.getInt16(this.pos); this.pos += 2; return x; }
  u32() { const x = this.v.getUint32(this.pos); this.pos += 4; return x; }
  /** UIntBase128 (§4.1). */
  base128() {
    let n = 0;
    for (let i = 0; i < 5; i++) {
      const b = this.u8();
      if (i === 0 && b === 0x80) throw new Error('WOFF2: bad UIntBase128');
      n = n * 128 + (b & 0x7f);
      if (!(b & 0x80)) return n;
    }
    throw new Error('WOFF2: UIntBase128 too long');
  }
  /** 255UInt16 (§4.2). */
  u255() {
    const c = this.u8();
    if (c === 253) return this.u16();
    if (c === 255) return this.u8() + 253;
    if (c === 254) return this.u8() + 506;
    return c;
  }
  bytes(n: number) { const off = this.v.byteOffset - this.b.byteOffset + this.pos; this.pos += n; return this.b.subarray(off, off + n); }
}

interface Entry { tag: number; transform: number; origLength: number; length: number; data?: Uint8Array }

export function woff2ToSfnt(bytes: Uint8Array): Uint8Array {
  if (!brotli) throw new Error('WOFF2 needs a Brotli decoder (setBrotliDecoder)');
  const r = new Reader(bytes);
  if (r.u32() !== 0x774f4632) throw new Error('not a WOFF2 font');
  const flavor = r.u32();
  if (flavor === 0x74746366) throw new Error('WOFF2 font collections are not read');
  r.u32(); // length
  const numTables = r.u16();
  r.u16(); // reserved
  r.u32(); // totalSfntSize
  const compressedSize = r.u32();
  r.pos = 48;
  const entries: Entry[] = [];
  for (let i = 0; i < numTables; i++) {
    const flags = r.u8();
    const tag = (flags & 63) === 63 ? r.u32() : tagNum(KNOWN_TAGS[flags & 63]);
    const transform = flags >> 6;
    const origLength = r.base128();
    // glyf and loca: version 0 is the transform, 3 none. Every other table: 0 is none.
    const transformed = tag === GLYF || tag === LOCA ? transform === 0 : transform !== 0;
    const length = transformed ? r.base128() : origLength;
    entries.push({ tag, transform: transformed ? 1 : 0, origLength, length });
  }
  const stream = brotli(bytes.subarray(r.pos, r.pos + compressedSize));
  let at = 0;
  for (const e of entries) { e.data = stream.subarray(at, at + e.length); at += e.length; }
  const byTag = new Map(entries.map((e) => [e.tag, e]));

  const glyf = byTag.get(GLYF), loca = byTag.get(LOCA);
  let xMins: Int16Array | undefined;
  if (glyf?.transform) {
    const rebuilt = rebuildGlyf(glyf.data!);
    glyf.data = rebuilt.glyf;
    loca!.data = rebuilt.loca;
    loca!.transform = 0;
    glyf.transform = 0;
    xMins = rebuilt.xMins;
    // head.indexToLocFormat follows the format the glyphs were rebuilt in.
    const head = byTag.get(HEAD)!;
    head.data = head.data!.slice();
    new DataView(head.data.buffer).setInt16(50, rebuilt.indexFormat);
  }
  const hmtx = byTag.get(HMTX);
  if (hmtx?.transform) {
    const numGlyphs = new DataView(byTag.get(MAXP)!.data!.buffer, byTag.get(MAXP)!.data!.byteOffset).getUint16(4);
    const hhea = byTag.get(HHEA)!.data!;
    const numHMetrics = new DataView(hhea.buffer, hhea.byteOffset).getUint16(34);
    hmtx.data = rebuildHmtx(hmtx.data!, numGlyphs, numHMetrics, xMins ?? glyphXMins(byTag, numGlyphs));
    hmtx.transform = 0;
  }
  return sfnt(flavor, entries);
}

/** The xMin of every glyph, from glyf and loca as they are (hmtx transformed without glyf transformed). */
function glyphXMins(byTag: Map<number, Entry>, numGlyphs: number): Int16Array {
  const out = new Int16Array(numGlyphs);
  const head = byTag.get(HEAD)!.data!, glyf = byTag.get(GLYF)?.data, loca = byTag.get(LOCA)?.data;
  if (!glyf || !loca) return out;
  const long = new DataView(head.buffer, head.byteOffset).getInt16(50) === 1;
  const lv = new DataView(loca.buffer, loca.byteOffset, loca.byteLength), gv = new DataView(glyf.buffer, glyf.byteOffset, glyf.byteLength);
  for (let i = 0; i < numGlyphs; i++) {
    const a = long ? lv.getUint32(i * 4) : lv.getUint16(i * 2) * 2, b = long ? lv.getUint32(i * 4 + 4) : lv.getUint16(i * 2 + 2) * 2;
    if (b > a) out[i] = gv.getInt16(a + 2);
  }
  return out;
}

const withSign = (flag: number, base: number) => (flag & 1 ? base : -base);

/** §5.1: the transformed glyf table → glyf and loca. */
function rebuildGlyf(data: Uint8Array): { glyf: Uint8Array; loca: Uint8Array; indexFormat: number; xMins: Int16Array } {
  const h = new Reader(data);
  h.u16(); // reserved
  const optionFlags = h.u16();
  const numGlyphs = h.u16();
  const indexFormat = h.u16();
  const sizes = Array.from({ length: 7 }, () => h.u32());
  let off = h.pos;
  const streams = sizes.map((n) => { const s = new Reader(data, off, off + n); off += n; return s; });
  const [nContourS, nPointsS, flagS, glyphS, compositeS, bboxS, instrS] = streams;
  const overlap = optionFlags & 1 ? data.subarray(off, off + ((numGlyphs + 7) >> 3)) : null;
  const bitmapLen = 4 * ((numGlyphs + 31) >> 5);
  const bboxBitmap = bboxS.bytes(bitmapLen);
  const hasBbox = (i: number) => (bboxBitmap[i >> 3] & (0x80 >> (i & 7))) !== 0;

  const parts: Uint8Array[] = [];
  const offsets = new Uint32Array(numGlyphs + 1);
  const xMins = new Int16Array(numGlyphs);
  let total = 0;
  const pad = indexFormat ? 4 : 2;
  for (let i = 0; i < numGlyphs; i++) {
    const nContours = nContourS.i16();
    let glyph: Uint8Array;
    if (nContours === 0) glyph = new Uint8Array(0);
    else if (nContours > 0) {
      const ends: number[] = [];
      let nPoints = 0;
      for (let c = 0; c < nContours; c++) { nPoints += nPointsS.u255(); ends.push(nPoints - 1); }
      const xs = new Int32Array(nPoints), ys = new Int32Array(nPoints), on = new Uint8Array(nPoints);
      let x = 0, y = 0;
      for (let p = 0; p < nPoints; p++) {
        const fl = flagS.u8();
        on[p] = fl & 0x80 ? 0 : 1;
        const f = fl & 0x7f;
        let dx: number, dy: number;
        if (f < 10) { dx = 0; dy = withSign(f, ((f & 14) << 7) + glyphS.u8()); }
        else if (f < 20) { dx = withSign(f, (((f - 10) & 14) << 7) + glyphS.u8()); dy = 0; }
        else if (f < 84) { const b0 = f - 20, b1 = glyphS.u8(); dx = withSign(f, 1 + (b0 & 0x30) + (b1 >> 4)); dy = withSign(f >> 1, 1 + ((b0 & 0x0c) << 2) + (b1 & 0x0f)); }
        else if (f < 120) { const b0 = f - 84, b1 = glyphS.u8(), b2 = glyphS.u8(); dx = withSign(f, 1 + (Math.floor(b0 / 12) << 8) + b1); dy = withSign(f >> 1, 1 + (((b0 % 12) >> 2) << 8) + b2); }
        else if (f < 124) { const b1 = glyphS.u8(), b2 = glyphS.u8(), b3 = glyphS.u8(); dx = withSign(f, (b1 << 4) + (b2 >> 4)); dy = withSign(f >> 1, ((b2 & 0x0f) << 8) + b3); }
        else { const b1 = glyphS.u8(), b2 = glyphS.u8(), b3 = glyphS.u8(), b4 = glyphS.u8(); dx = withSign(f, (b1 << 8) + b2); dy = withSign(f >> 1, (b3 << 8) + b4); }
        x += dx; y += dy;
        xs[p] = x; ys[p] = y;
      }
      const instrLen = glyphS.u255();
      const instr = instrS.bytes(instrLen);
      let box: number[];
      if (hasBbox(i)) box = [bboxS.i16(), bboxS.i16(), bboxS.i16(), bboxS.i16()];
      else {
        let x0 = Infinity, y0 = Infinity, x1 = -Infinity, y1 = -Infinity;
        for (let p = 0; p < nPoints; p++) { x0 = Math.min(x0, xs[p]); y0 = Math.min(y0, ys[p]); x1 = Math.max(x1, xs[p]); y1 = Math.max(y1, ys[p]); }
        box = nPoints ? [x0, y0, x1, y1] : [0, 0, 0, 0];
      }
      glyph = simpleGlyph(nContours, box, ends, instr, xs, ys, on, !!overlap && (overlap[i >> 3] & (0x80 >> (i & 7))) !== 0);
      xMins[i] = box[0];
    } else {
      // A composite: its components from the composite stream, as they are in glyf.
      const start = compositeS.pos;
      let flags: number, haveInstr = false;
      do {
        flags = compositeS.u16();
        compositeS.u16(); // glyph index
        compositeS.pos += flags & 1 ? 4 : 2;
        if (flags & 0x8) compositeS.pos += 2;
        else if (flags & 0x40) compositeS.pos += 4;
        else if (flags & 0x80) compositeS.pos += 8;
        if (flags & 0x100) haveInstr = true;
      } while (flags & 0x20);
      const comps = compositeS.b.subarray(compositeS.v.byteOffset - compositeS.b.byteOffset + start, compositeS.v.byteOffset - compositeS.b.byteOffset + compositeS.pos);
      if (!hasBbox(i)) throw new Error('WOFF2: a composite glyph without its bounding box');
      const box = [bboxS.i16(), bboxS.i16(), bboxS.i16(), bboxS.i16()];
      let instr = new Uint8Array(0);
      if (haveInstr) instr = instrS.bytes(glyphS.u255()) as Uint8Array<ArrayBuffer>;
      glyph = new Uint8Array(10 + comps.length + (haveInstr ? 2 + instr.length : 0));
      const v = new DataView(glyph.buffer);
      v.setInt16(0, -1);
      box.forEach((b, k) => v.setInt16(2 + 2 * k, b));
      glyph.set(comps, 10);
      if (haveInstr) { v.setUint16(10 + comps.length, instr.length); glyph.set(instr, 12 + comps.length); }
      xMins[i] = box[0];
    }
    offsets[i] = total;
    const padded = (glyph.length + pad - 1) & ~(pad - 1);
    if (padded > glyph.length) { const g = new Uint8Array(padded); g.set(glyph); glyph = g; }
    parts.push(glyph);
    total += glyph.length;
  }
  offsets[numGlyphs] = total;
  const glyf = new Uint8Array(total);
  let p = 0;
  for (const g of parts) { glyf.set(g, p); p += g.length; }
  if (!indexFormat && total > 0x1fffe) throw new Error('WOFF2: the glyphs are past what a short loca can point at');
  const loca = new Uint8Array((numGlyphs + 1) * (indexFormat ? 4 : 2));
  const lv = new DataView(loca.buffer);
  for (let i = 0; i <= numGlyphs; i++) indexFormat ? lv.setUint32(i * 4, offsets[i]) : lv.setUint16(i * 2, offsets[i] >> 1);
  return { glyf, loca, indexFormat, xMins };
}

/**
 * A simple glyph in glyf's form, with short coordinates where they fit and repeated flags
 * counted, as Google writes it: written out one by one, they took a face of 131 KB past what
 * its short loca can point at (Gowun Batang).
 */
function simpleGlyph(nContours: number, box: number[], ends: number[], instr: Uint8Array, xs: Int32Array, ys: Int32Array, on: Uint8Array, overlapSimple: boolean): Uint8Array {
  const n = xs.length;
  const flags = new Uint8Array(n);
  const xb: number[] = [], yb: number[] = [];
  let px = 0, py = 0;
  for (let i = 0; i < n; i++) {
    let f = on[i] ? 1 : 0;
    if (i === 0 && overlapSimple) f |= 0x40;
    const dx = xs[i] - px, dy = ys[i] - py;
    px = xs[i]; py = ys[i];
    if (dx === 0) f |= 0x10;
    else if (dx >= -255 && dx <= 255) { f |= 0x02 | (dx > 0 ? 0x10 : 0); xb.push(Math.abs(dx)); }
    else xb.push((dx >> 8) & 255, dx & 255);
    if (dy === 0) f |= 0x20;
    else if (dy >= -255 && dy <= 255) { f |= 0x04 | (dy > 0 ? 0x20 : 0); yb.push(Math.abs(dy)); }
    else yb.push((dy >> 8) & 255, dy & 255);
    flags[i] = f;
  }
  const fb: number[] = [];
  for (let i = 0; i < n;) {
    let j = i + 1;
    while (j < n && flags[j] === flags[i] && j - i < 256) j++;
    if (j - i > 1) fb.push(flags[i] | 8, j - i - 1); else fb.push(flags[i]);
    i = j;
  }
  const out = new Uint8Array(10 + 2 * nContours + 2 + instr.length + fb.length + xb.length + yb.length);
  const v = new DataView(out.buffer);
  v.setInt16(0, nContours);
  box.forEach((b, k) => v.setInt16(2 + 2 * k, b));
  let o = 10;
  for (const e of ends) { v.setUint16(o, e); o += 2; }
  v.setUint16(o, instr.length); o += 2;
  out.set(instr, o); o += instr.length;
  out.set(fb, o); o += fb.length;
  out.set(xb, o); o += xb.length;
  out.set(yb, o);
  return out;
}

/** §5.4: hmtx with left side bearings left out → hmtx. */
function rebuildHmtx(data: Uint8Array, numGlyphs: number, numHMetrics: number, xMins: Int16Array): Uint8Array {
  const r = new Reader(data);
  const flags = r.u8();
  const adv = Array.from({ length: numHMetrics }, () => r.u16());
  const lsb = new Int16Array(numGlyphs);
  for (let i = 0; i < numHMetrics; i++) lsb[i] = flags & 1 ? xMins[i] : r.i16();
  for (let i = numHMetrics; i < numGlyphs; i++) lsb[i] = flags & 2 ? xMins[i] : r.i16();
  const out = new Uint8Array(numHMetrics * 4 + (numGlyphs - numHMetrics) * 2);
  const v = new DataView(out.buffer);
  for (let i = 0; i < numHMetrics; i++) { v.setUint16(i * 4, adv[i]); v.setInt16(i * 4 + 2, lsb[i]); }
  for (let i = numHMetrics; i < numGlyphs; i++) v.setInt16(numHMetrics * 4 + (i - numHMetrics) * 2, lsb[i]);
  return out;
}

function checksum(d: Uint8Array): number {
  let sum = 0;
  const v = new DataView(d.buffer, d.byteOffset, d.byteLength);
  const whole = d.length & ~3;
  for (let i = 0; i < whole; i += 4) sum = (sum + v.getUint32(i)) >>> 0;
  if (whole < d.length) { let last = 0; for (let i = whole; i < whole + 4; i++) last = (last << 8) | (i < d.length ? d[i] : 0); sum = (sum + (last >>> 0)) >>> 0; }
  return sum;
}

/** The tables as an sfnt, its directory sorted by tag, with checksums and head's adjustment. */
function sfnt(flavor: number, entries: Entry[]): Uint8Array {
  const tables = [...entries].sort((a, b) => a.tag - b.tag);
  const n = tables.length;
  let size = 12 + 16 * n;
  for (const t of tables) size += (t.data!.length + 3) & ~3;
  const out = new Uint8Array(size);
  const v = new DataView(out.buffer);
  let pow = 1, log = 0;
  while (pow * 2 <= n) { pow *= 2; log++; }
  v.setUint32(0, flavor); v.setUint16(4, n); v.setUint16(6, pow * 16); v.setUint16(8, log); v.setUint16(10, n * 16 - pow * 16);
  let off = 12 + 16 * n, headAt = -1;
  tables.forEach((t, i) => {
    let d = t.data!;
    if (t.tag === HEAD) { d = d.slice(); new DataView(d.buffer).setUint32(8, 0); headAt = off; }
    const rec = 12 + 16 * i;
    v.setUint32(rec, t.tag); v.setUint32(rec + 4, checksum(d)); v.setUint32(rec + 8, off); v.setUint32(rec + 12, d.length);
    out.set(d, off);
    off += (d.length + 3) & ~3;
  });
  if (headAt >= 0) v.setUint32(headAt + 8, (0xb1b0afba - checksum(out)) >>> 0);
  return out;
}
