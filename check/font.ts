// What a font file covers and allows, read from its own tables and nothing else: no shaping, so no HarfBuzz.
import type { CheckOptions } from '../document/src/check';
import { draws } from '../fonts/draws';
import { embeddingOf, woffToSfnt } from '../fonts/woff';

type FontOf = NonNullable<CheckOptions['font']>;

/** The characters of an sfnt's `cmap`: format 12 where there is one, else format 4. */
export function coverOf(sfnt: Uint8Array): Set<number> {
  const v = new DataView(sfnt.buffer, sfnt.byteOffset, sfnt.byteLength), out = new Set<number>();
  let cmap = -1;
  for (let i = 0; i < v.getUint16(4); i++) if (v.getUint32(12 + 16 * i) === 0x636d6170) cmap = v.getUint32(12 + 16 * i + 8);
  if (cmap < 0) return out;
  const tables = Array.from({ length: v.getUint16(cmap + 2) }, (_, i) => {
    const r = cmap + 4 + 8 * i, platform = v.getUint16(r), encoding = v.getUint16(r + 2), at = cmap + v.getUint32(r + 4);
    return { at, format: v.getUint16(at), unicode: platform === 0 || (platform === 3 && (encoding === 1 || encoding === 10)), symbol: platform === 3 && encoding === 0 };
  });
  const t = tables.find((x) => x.unicode && x.format === 12) ?? tables.find((x) => x.unicode && x.format === 4) ?? tables.find((x) => x.symbol && x.format === 4);
  if (!t) return out;
  if (t.format === 12) {
    for (let i = 0, n = v.getUint32(t.at + 12); i < n; i++) {
      const g = t.at + 16 + 12 * i, from = v.getUint32(g), to = Math.min(v.getUint32(g + 4), 0x10ffff), glyph = v.getUint32(g + 8);
      for (let c = from; c <= to; c++) if (glyph + c - from) out.add(c);
    }
    return out;
  }
  const n = v.getUint16(t.at + 6) / 2, ends = t.at + 14, starts = ends + 2 * n + 2, deltas = starts + 2 * n, offsets = deltas + 2 * n;
  for (let i = 0; i < n; i++) {
    const from = v.getUint16(starts + 2 * i), to = v.getUint16(ends + 2 * i), delta = v.getUint16(deltas + 2 * i), at = offsets + 2 * i, off = v.getUint16(at);
    for (let c = from; c <= to && c < 0xffff; c++) {
      const place = at + off + 2 * (c - from), raw = off === 0 ? c : place + 2 <= v.byteLength ? v.getUint16(place) : 0;
      if ((off === 0 || raw) && ((raw + delta) & 0xffff)) out.add(c);
    }
  }
  return out;
}

/** Reads the fonts of a file for the check. One that cannot be read here is told to `unread`, and is not held to its rules. */
export function fontReader(unread: (family: string, why: string) => void): FontOf {
  return (f) => {
    try {
      const sfnt = woffToSfnt(f.data), covers = coverOf(sfnt), may = embeddingOf(sfnt);
      return { covers: (cp) => draws(covers, cp), embeddable: may.editable, unsure: may.unsure };
    } catch (e) {
      unread(f.family, (e as Error).message);
      return { covers: () => true, embeddable: true };
    }
  };
}
