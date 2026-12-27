// The fonts a Word file carries (word/fontTable.xml, ECMA-376 part 1, §17.8.1): each is a font
// file whose first 32 bytes are mixed with a key that stands beside its name. What a font lets
// be done with it is not asked here: this package does not read font files.
import type { Zip } from './zip';

export interface CarriedFont {
  /** The name the text calls it by. */
  family: string;
  weight: 400 | 700;
  style: 'normal' | 'italic';
  /** As it was before Word mixed it: TrueType or OpenType. */
  data: Uint8Array;
  /** Word kept only the letters the text had. */
  subset?: true;
}

const FACES: [string, CarriedFont['weight'], CarriedFont['style']][] = [['Regular', 400, 'normal'], ['Bold', 700, 'normal'], ['Italic', 400, 'italic'], ['BoldItalic', 700, 'italic']];
const attr = (tag: string, name: string) => tag.match(new RegExp(`\\s${name}="([^"]*)"`))?.[1];
const plain = (s: string) => s.replace(/&(quot|apos|lt|gt|amp);/g, (_a, n: string) => ({ quot: '"', apos: "'", lt: '<', gt: '>', amp: '&' })[n]!);
const isFont = (b: Uint8Array) => b.length > 12 && [0x00010000, 0x74727565, 0x4f54544f].includes(((b[0] << 24) | (b[1] << 16) | (b[2] << 8) | b[3]) >>> 0);

/** The first 32 bytes, twice sixteen, against the bytes of the key from its last to its first. */
function unmixed(data: Uint8Array, key: string): Uint8Array {
  const hex = key.replace(/[^\da-f]/gi, '');
  if (hex.length !== 32 || data.length < 32) return data;
  const out = data.slice();
  for (let i = 0; i < 32; i++) out[i] ^= parseInt(hex.slice(30 - 2 * (i % 16), 32 - 2 * (i % 16)), 16);
  return out;
}

/** The fonts in the file that are fonts. One that is empty or cut is as one that is not there. */
export function carriedFonts(zip: Zip): CarriedFont[] {
  const table = zip.text('word/fontTable.xml');
  if (!table?.includes('<w:embed')) return [];
  const parts = new Map([...(zip.text('word/_rels/fontTable.xml.rels') ?? '').matchAll(/<Relationship\s[^>]*>/g)].map(([r]) => [attr(r, 'Id'), attr(r, 'Target')]));
  const out: CarriedFont[] = [];
  for (const [, head, body] of table.matchAll(/<w:font(\s[^>]*[^/])>([\s\S]*?)<\/w:font>/g)) {
    const family = plain(attr(head, 'w:name') ?? '').trim();
    if (!family) continue;
    for (const [face, weight, style] of FACES) {
      const tag = body.match(new RegExp(`<w:embed${face}\\s[^>]*>`))?.[0], target = tag && parts.get(attr(tag, 'r:id'));
      const raw = target && zip.bin(target.startsWith('/') ? target.slice(1) : `word/${target}`);
      if (!raw) continue;
      const data = isFont(raw) ? raw : unmixed(raw, attr(tag, 'w:fontKey') ?? '');
      if (isFont(data)) out.push({ family, weight, style, data, ...(/^(1|true|on)$/.test(attr(tag, 'w:subsetted') ?? '') ? { subset: true as const } : {}) });
    }
  }
  return out;
}
