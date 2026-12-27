// WOFF 1.0 → plain sfnt (TrueType/OpenType), so HarfBuzz reads the same font file the
// browser draws with. HarfBuzz itself reads only sfnt. WOFF 1.0 is zlib per table
// (W3C WOFF File Format 1.0); WOFF2 goes to woff2.ts.
import { unzlibSync, zlibSync } from 'fflate';
import { woff2ToSfnt } from './woff2';

/** A font unpacked: the largest there are, of all Chinese, come to tens of millions of bytes. */
const LARGEST = 2 ** 28;

export function woffToSfnt(input: ArrayBuffer | Uint8Array): Uint8Array {
  const bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
  const src = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const signature = src.getUint32(0);
  if (signature === 0x774f4632) return woff2ToSfnt(bytes);
  if (signature !== 0x774f4646) {
    // Already sfnt (0x00010000 or 'OTTO' or 'true'): return as is.
    if ([0x00010000, 0x4f54544f, 0x74727565].includes(signature)) return bytes;
    throw new Error('not a WOFF, WOFF2 or sfnt font');
  }
  const flavor = src.getUint32(4);
  const numTables = src.getUint16(12);
  const totalSfntSize = src.getUint32(16);

  let total = 0;
  const tables: { tag: number; checksum: number; data: Uint8Array }[] = [];
  for (let i = 0; i < numTables; i++) {
    const at = 44 + i * 20;
    const tag = src.getUint32(at);
    const offset = src.getUint32(at + 4);
    const compLength = src.getUint32(at + 8);
    const origLength = src.getUint32(at + 12);
    const checksum = src.getUint32(at + 16);
    const raw = bytes.subarray(offset, offset + compLength);
    if ((total += origLength) > LARGEST) throw new Error('a font too large to read');
    // No more is unpacked than the table says it is.
    const data = compLength < origLength ? unzlibSync(raw, { out: new Uint8Array(origLength) }) : raw;
    if (data.length !== origLength) throw new Error('WOFF table length mismatch');
    tables.push({ tag, checksum, data });
  }

  const out = new Uint8Array(Math.max(totalSfntSize, 12 + 16 * numTables + tables.reduce((n, t) => n + ((t.data.length + 3) & ~3), 0)));
  const dst = new DataView(out.buffer);
  let pow = 1;
  let log = 0;
  while (pow * 2 <= numTables) { pow *= 2; log++; }
  dst.setUint32(0, flavor);
  dst.setUint16(4, numTables);
  dst.setUint16(6, pow * 16);
  dst.setUint16(8, log);
  dst.setUint16(10, numTables * 16 - pow * 16);
  let offset = 12 + 16 * numTables;
  tables.forEach((t, i) => {
    const rec = 12 + i * 16;
    dst.setUint32(rec, t.tag);
    dst.setUint32(rec + 4, t.checksum);
    dst.setUint32(rec + 8, offset);
    dst.setUint32(rec + 12, t.data.length);
    out.set(t.data, offset);
    offset += (t.data.length + 3) & ~3;
  });
  return out;
}

/** sfnt → WOFF 1.0, each table zlib-compressed where that makes it smaller: what a file embeds for a renderer without Brotli. */
export function sfntToWoff(input: Uint8Array): Uint8Array {
  const src = new DataView(input.buffer, input.byteOffset, input.byteLength);
  const flavor = src.getUint32(0);
  const numTables = src.getUint16(4);
  const tables: { tag: number; checksum: number; orig: Uint8Array; data: Uint8Array }[] = [];
  for (let i = 0; i < numTables; i++) {
    const rec = 12 + 16 * i;
    const off = src.getUint32(rec + 8), len = src.getUint32(rec + 12);
    const orig = input.subarray(off, off + len);
    const packed = zlibSync(orig, { level: 9 });
    tables.push({ tag: src.getUint32(rec), checksum: src.getUint32(rec + 4), orig, data: packed.length < orig.length ? packed : orig });
  }
  const size = 44 + 20 * numTables + tables.reduce((n, t) => n + ((t.data.length + 3) & ~3), 0);
  const out = new Uint8Array(size);
  const dst = new DataView(out.buffer);
  dst.setUint32(0, 0x774f4646);
  dst.setUint32(4, flavor);
  dst.setUint32(8, size);
  dst.setUint16(12, numTables);
  dst.setUint32(16, 12 + 16 * numTables + tables.reduce((n, t) => n + ((t.orig.length + 3) & ~3), 0));
  let off = 44 + 20 * numTables;
  tables.forEach((t, i) => {
    const rec = 44 + 20 * i;
    dst.setUint32(rec, t.tag);
    dst.setUint32(rec + 4, off);
    dst.setUint32(rec + 8, t.data.length);
    dst.setUint32(rec + 12, t.orig.length);
    dst.setUint32(rec + 16, t.checksum);
    out.set(t.data, off);
    off += (t.data.length + 3) & ~3;
  });
  return out;
}

/**
 * OS/2 fsType of an sfnt, as `leaveOf` reads it. May it go into an editable file?
 * Installable (0) and editable (bit 3) yes; restricted (bit 1, alone), preview and print
 * (bit 2, which allows only a document opened to read) and bitmap only (bit 9) no. In a PDF, preview and print too.
 */
export const mayEmbed = (fsType: number): { editable: boolean; print: boolean } => {
  const editable = (fsType & 0x0200) === 0 && ((fsType & 0x000e) === 0 || (fsType & 0x0008) !== 0);
  return { editable, print: editable || ((fsType & 0x0200) === 0 && (fsType & 0x0004) !== 0) };
};
/** Bit 8: the font goes in whole, and is not cut down to the letters used. */
export const mustBeWhole = (fsType: number): boolean => (fsType & 0x0100) !== 0;

/**
 * fsType by the version of its table. Before version 2 only the low four bits are read; until version 2 more
 * than one of bits 1-3 is the most that any of them allows; from version 3 that contradicts itself. That, a reserved bit, and no table at
 * all give no leave: they are read as restricted (2).
 */
export const leaveOf = (version: number | undefined, fsType: number): number => {
  if (version === undefined) return 2;
  const bits = version < 2 ? fsType & 0xf : fsType, base = bits & 0xe, one = base === 0 || (base & (base - 1)) === 0;
  if (bits & ~0x030e || (!one && version > 2)) return 2 | (bits & 0x0300);
  return (bits & 0x0300) | (one ? base : base & 8 ? 8 : 4);
};

/** `unsure`: a table that is missing, contradicts itself or has a reserved bit, which is no permission (core.md, font-permission-unknown). */
export function embeddingOf(sfnt: Uint8Array): { fsType: number; editable: boolean; print: boolean; unsure?: true } {
  const v = new DataView(sfnt.buffer, sfnt.byteOffset, sfnt.byteLength);
  for (let i = 0; i < v.getUint16(4); i++) {
    const rec = 12 + 16 * i;
    if (v.getUint32(rec) !== 0x4f532f32) continue;
    const at = v.getUint32(rec + 8), version = v.getUint16(at), said = v.getUint16(at + 8), fsType = leaveOf(version, said);
    // Restricted, though the font itself does not say so.
    const sure = fsType === (version < 2 ? said & 0xf : said) || !(fsType & 2);
    return { fsType, ...mayEmbed(fsType), ...(sure ? {} : { unsure: true as const }) };
  }
  return { fsType: leaveOf(undefined, 0), ...mayEmbed(leaveOf(undefined, 0)), unsure: true };
}

/** What a font file says of itself. */
export interface FontAbout {
  family: string; full: string; version: string; weight: number; italic: boolean; fsType: number;
  /** Tells one file from another of the same name: the checksum in it, and its length. */
  mark: string;
  /** Why it cannot be used here, when it cannot. */
  not?: 'variable' | 'color' | 'collection' | 'broken';
}

export function aboutFont(sfnt: Uint8Array): FontAbout {
  const out: FontAbout = { family: '', full: '', version: '', weight: 400, italic: false, fsType: leaveOf(undefined, 0), mark: '' };
  try {
    const v = new DataView(sfnt.buffer, sfnt.byteOffset, sfnt.byteLength), tables = new Map<string, number>();
    if (v.getUint32(0) === 0x74746366) return { ...out, not: 'collection' };
    if (![0x00010000, 0x74727565, 0x4f54544f].includes(v.getUint32(0))) return { ...out, not: 'broken' };
    for (let i = 0; i < v.getUint16(4); i++) { const rec = 12 + 16 * i; tables.set(String.fromCharCode(...sfnt.subarray(rec, rec + 4)), v.getUint32(rec + 8)); }
    const os2 = tables.get('OS/2'), head = tables.get('head')!, name = tables.get('name')!;
    if (os2 !== undefined) { out.weight = v.getUint16(os2 + 4); out.fsType = leaveOf(v.getUint16(os2), v.getUint16(os2 + 8)); out.italic = (v.getUint16(os2 + 62) & 0x201) !== 0; }
    out.italic ||= (v.getUint16(head + 44) & 2) !== 0;
    out.mark = `${v.getUint32(head + 8).toString(16)}-${sfnt.length}`;
    // Names in UTF-16 (Windows, Unicode), English first: 16 or 1 the family, 4 the whole name, 5 the version.
    const named = new Map<number, { text: string; rank: number }>(), at = name + v.getUint16(name + 4);
    for (let i = 0; i < v.getUint16(name + 2); i++) {
      const rec = name + 6 + 12 * i, platform = v.getUint16(rec), lang = v.getUint16(rec + 4), id = v.getUint16(rec + 6), len = v.getUint16(rec + 8), from = at + v.getUint16(rec + 10);
      if (![1, 4, 5, 16].includes(id) || (platform === 1 && lang !== 0)) continue;
      const rank = platform === 3 && lang === 0x0409 ? 3 : platform === 0 || platform === 3 ? 2 : 1, was = named.get(id);
      if (was && was.rank >= rank) continue;
      let text = '';
      if (platform === 1) for (let k = 0; k < len; k++) text += String.fromCharCode(v.getUint8(from + k));
      else for (let k = 0; k + 1 < len; k += 2) text += String.fromCharCode(v.getUint16(from + k));
      named.set(id, { text: text.trim(), rank });
    }
    out.family = named.get(16)?.text ?? named.get(1)?.text ?? '';
    out.full = named.get(4)?.text ?? out.family;
    out.version = named.get(5)?.text ?? '';
    if (tables.has('fvar')) out.not = 'variable';
    else if (['sbix', 'CBDT', 'COLR'].some((t) => tables.has(t))) out.not = 'color';
    // The name is written in the style sheet, between quotes.
    else if (!/^[^"\\<>{};\r\n]{1,200}$/.test(out.family)) out.not = 'broken';
    return out;
  } catch { return { ...out, not: 'broken' }; }
}
