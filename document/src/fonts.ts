// Fonts a file carries: reading them from @font-face with
// data:, and choosing on save which of the app's fonts to embed. The choice is the one the
// engine makes with the app's library: for each character, the first family of its
// font-family chain that has it, then the fallback families; in a family, the weight nearest
// to the one asked for (above 500 the heavier first) and the style; of a family split by
// unicode-range, the parts that hold characters of the document. A file laid out with what
// it carries then gives the lines the app gave. A font that may not be embedded is not: a
// free one that covers the same characters stands for it under its name, with a report.
// This package does not read font files: the app's FontSource says what each face covers and
// whether it may be embedded (OS/2 fsType, read in layout).
import { readingOf } from './ruby';
import { drawnText } from './letters';
import { LEADER } from './tabs';
import { fontFacesOf } from './css';
import { decodeBase64, saidOf } from './image';
import { styledText, type MathEl } from './math';
import { readSvg } from './svg';
import type { Doc, InlineImage, InlineStyle, SourceTree } from './model';
import type { ContentPart, PageSetup } from './page';

/** A font file the file carries, as the app chose it. */
export interface EmbeddedFont {
  family: string;
  weight: number;
  style: 'normal' | 'italic';
  unicodeRange?: string;
  /** The size of its letters against the font size (size-adjust), 1 when it is not said. */
  sizeAdjust?: number;
  data: Uint8Array;
  format: 'woff' | 'woff2' | 'truetype' | 'opentype';
}

/** A face of the app's library: the file, what it covers, and whether it may go into a file. */
export interface AppFace extends EmbeddedFont {
  covers(cp: number): boolean;
  /** False when OS/2 fsType restricts embedding in an editable document (restricted, preview and print, bitmap only). */
  embeddable: boolean;
  /** It may be in a PDF all the same (preview and print). */
  printable?: boolean;
  /** It came inside the document, which may be the only place that has it. */
  carried?: true;
  /** It says no, and whoever writes said they have a licence to pass it on. */
  licensed?: true;
  /** The version its file says, and what tells that file from another of the same name. */
  version?: string;
  mark?: string;
}

/** What the fonts are chosen for: a file that is edited, a PDF, or the project of whoever writes, which may lean on a font of the computer. */
export type FontsFor = 'file' | 'print' | 'project';
/** A font a project leans on and does not hold. Without `weight`: a family the document names and that was not here when it was saved. */
export interface LocalFont { family: string; weight?: number; style?: 'normal' | 'italic'; version?: string; mark?: string }

export interface FontSource {
  /** The app's faces of a family, in the order they are defined (a later one wins where two cover a character). */
  faces(family: string): AppFace[];
  /** Families tried after a chain, for what none of it covers (the app's fallback, as the renderer in the file has it). */
  fallback: string[];
  /** Free families, in order, that may stand for one that may not be embedded. */
  substitutes: string[];
  /** A font as the renderer in the file reads it: WOFF2 to WOFF, for a renderer without Brotli. */
  forEmbedding?(f: EmbeddedFont): EmbeddedFont;
}

/** The app's font for equations: one with a MATH table. */
export const MATH_FONT = 'STIX Two Math';
/** Every letter an equation may draw: a minus is not a hyphen there, and one letter of a name leans. */
const lettersOf = (m: MathEl): string => (m.text !== undefined ? m.tag === 'mi' && [...m.text].length === 1 && m.attrs?.mathvariant !== 'normal' ? styledText(m.text, 'italic') : m.tag === 'mo' ? m.text.replace(/-/g, '−') : m.text : m.kids.map(lettersOf).join('')) + (/^(msqrt|mroot)$/.test(m.tag) ? '√' : '');
export const GENERIC = new Set(['serif', 'sans-serif', 'monospace', 'cursive', 'fantasy', 'system-ui', 'math', 'emoji', 'fangsong']);
const MIME_FORMAT: Record<string, EmbeddedFont['format']> = { 'font/woff2': 'woff2', 'font/woff': 'woff', 'application/font-woff': 'woff', 'font/ttf': 'truetype', 'font/otf': 'opentype', 'application/x-font-ttf': 'truetype', 'font/sfnt': 'truetype' };


/** The format of font bytes by their signature. */
export function fontFormatOf(data: Uint8Array): EmbeddedFont['format'] | undefined {
  const sig = ((data[0] << 24) | (data[1] << 16) | (data[2] << 8) | data[3]) >>> 0;
  return sig === 0x774f4632 ? 'woff2' : sig === 0x774f4646 ? 'woff' : sig === 0x4f54544f ? 'opentype' : sig === 0x00010000 || sig === 0x74727565 ? 'truetype' : undefined;
}

/** The fonts a stylesheet embeds: every @font-face whose src has a data: URL, in order. */
export function embeddedFonts(css: string): EmbeddedFont[] {
  const out: EmbeddedFont[] = [];
  for (const f of fontFacesOf(css)) {
    const url = f.urls.find((u) => u.startsWith('data:'));
    if (!url) continue;
    const comma = url.indexOf(',');
    const head = url.slice(5, comma);
    const data = /;base64$/.test(head) ? decodeBase64(url.slice(comma + 1)) : new TextEncoder().encode(decodeURIComponent(url.slice(comma + 1)));
    const format = fontFormatOf(data) ?? MIME_FORMAT[head.split(';')[0]] ?? 'truetype';
    out.push({ family: f.family, weight: f.weight, style: f.style as 'normal' | 'italic', ...(f.unicodeRange ? { unicodeRange: f.unicodeRange } : {}), ...(f.sizeAdjust ? { sizeAdjust: f.sizeAdjust } : {}), data, format });
  }
  return out;
}

export function ranges(r: string | undefined): [number, number][] {
  if (!r) return [[0, 0x10ffff]];
  return r.split(',').flatMap((part) => {
    const m = part.trim().match(/^U\+([0-9A-Fa-f?]+)(?:-([0-9A-Fa-f]+))?$/);
    if (!m) return [];
    if (m[1].includes('?')) return [[parseInt(m[1].replace(/\?/g, '0'), 16), parseInt(m[1].replace(/\?/g, 'F'), 16)] as [number, number]];
    const a = parseInt(m[1], 16);
    return [[a, m[2] ? parseInt(m[2], 16) : a] as [number, number]];
  });
}
export const inRange = (rs: [number, number][], cp: number) => rs.some(([a, b]) => cp >= a && cp <= b);

/** Characters a counter in this style can write: page numbers in margin boxes and references. */
function counterChars(style: string): string {
  if (style === 'hebrew') return 'אבגדהוזחטיכלמנסעפצקרשת׳״\'"';
  if (style === 'pagehtml-daf') return 'אבגדהוזחטיכלמנסעפצקרשת׳״\u00a0';
  if (style.endsWith('roman')) return style.startsWith('upper') ? 'IVXLCDM' : 'ivxlcdm';
  if (style.endsWith('alpha')) return style.startsWith('upper') ? 'ABCDEFGHIJKLMNOPQRSTUVWXYZ' : 'abcdefghijklmnopqrstuvwxyz';
  return '0123456789';
}

/** Each style the document draws text in, with the characters it draws in it. */
export function usage(doc: Doc, page: PageSetup | undefined): Map<string, { style: InlineStyle; chars: Set<number> }> {
  const out = new Map<string, { style: InlineStyle; chars: Set<number>; n: number }>();
  // The style that last had each letter: a set is slow to ask once for every letter of a book.
  const last = new Uint32Array(0x10000);
  const add = (style: InlineStyle, text: string) => {
    let u = out.get(style.key);
    if (!u) out.set(style.key, (u = { style, chars: new Set(), n: out.size + 1 }));
    const { n, chars } = u, drawn = drawnText(text, style).text;
    // Spaces too: their width is the face's that has them.
    for (let i = 0; i < drawn.length; i++) {
      const c = drawn.charCodeAt(i);
      if (last[c] === n) continue;
      const cp = drawn.codePointAt(i)!;
      if (cp > 0xffff) i++; else if (c < 0xd800 || c > 0xdfff) last[c] = n;
      if (cp >= 0x20 && cp !== 0x2028) chars.add(cp);
    }
  };
  /** An equation: the font with its numbers, and the text's for what it has not. A drawing: the fonts of its words. */
  const ofImage = (im: InlineImage, style: InlineStyle) => {
    if (im.math) add({ ...style, key: `${style.key}\u0000math`, fontFamily: [MATH_FONT, 'math', ...style.fontFamily], fontWeight: 400, fontStyle: 'normal' }, lettersOf(im.math));
    else for (const i of /^data:image\/svg/.test(im.src) ? readSvg(im.src)?.items ?? [] : []) if (i.kind === 'text') {
      const fontFamily = i.family.split(',').map((f) => f.trim().replace(/^['"]|['"]$/g, '')).filter(Boolean);
      add({ ...style, key: `\u0000svg|${i.family}|${i.bold}|${i.italic}`, fontFamily: fontFamily.length ? fontFamily : style.fontFamily, fontWeight: i.bold ? 700 : 400, fontStyle: i.italic ? 'italic' : 'normal' }, i.text);
    }
  };
  const strings = new Map<string, string>();
  for (const b of doc.blocks) for (const s of b.format?.stringSet ?? []) strings.set(s.name, (strings.get(s.name) ?? '') + s.parts.map((p) => ('text' in p ? p.text : 'content' in p ? saidOf(b) : 'count' in p ? counterChars(p.style) : '')).join(''));
  for (const b of [...doc.blocks, ...Object.values(page?.running ?? {}).flat()]) {
    for (const r of b.runs ?? []) {
      if (r.image) { ofImage(r.image, r.style); continue; }
      const text = b.text.slice(r.start, r.end);
      add(r.style, text);
      // The hyphen that is drawn where a line parts a word.
      if (b.format?.hyphens !== 'none' && (b.format?.hyphens === 'auto' || text.includes('\u00ad'))) add(r.style, '-');
      const over = readingOf(r.style);
      if (over) add(r.style, over.text);
      if (r.ref) add(r.style, r.ref.what === 'string' ? strings.get(r.ref.target) ?? '' : counterChars(r.ref.style) + (!r.ref.what && r.ref.prefix ? r.ref.prefix.map((p) => ('text' in p ? p.text : counterChars(p.style))).join('') : ''));
      // What fills the way to a stop is drawn in the tab's own style.
      if (b.format?.tabStops && b.text.slice(r.start, r.end).includes('\t')) add(r.style, b.format.tabStops.map((s) => (s.leader ? LEADER[s.leader] : '')).join(''));
    }
    if (b.format?.marker) add(b.format.markerStyle ?? b.format.base, b.format.marker);
  }
  if (page) {
    const kinds = [page.kinds, ...Object.values(page.named)].flatMap((k) => [k.left, k.right, k.firstLeft, k.firstRight, ...(k.openLeft ? [k.openLeft, k.openRight!] : []), ...(k.blankLeft ? [k.blankLeft, k.blankRight!] : [])]);
    let words: string | undefined;
    for (const k of kinds) for (const box of k.boxes) {
      // Any word may be the first of a page.
      if (box.parts.some((p) => 'word' in p)) add(box.style, (words ??= [...new Set(doc.blocks.map((b) => b.text).join(''))].join('')));
      const text = box.parts.map((p: ContentPart) => ('text' in p ? p.text : 'counter' in p ? counterChars(p.style) : 'string' in p ? strings.get(p.string) ?? '' : '')).join('');
      add(box.style, text);
    }
    // The words on the line above the notes, and the numbers beside the lines.
    for (const k of kinds) {
      for (const n of [k.notes, ...Object.values(k.areas?.of ?? {})]) if (n?.content) add(n.content.style, n.content.parts.map((p) => ('text' in p ? p.text : '')).join(''));
      if (k.lineNumbers && page.body) add(page.body, '0123456789');
    }
  }
  return out;
}

/** The app's faces of one family that the engine draws this weight and style with: the nearest weight, the style if there is one. */
export function pick(faces: AppFace[], weight: number, italic: boolean): AppFace[] {
  if (!faces.length) return [];
  const byStyle = faces.filter((f) => (f.style === 'italic') === italic);
  const pool = byStyle.length ? byStyle : faces;
  const w = [...new Set(pool.map((f) => f.weight))].sort((a, b) => Math.abs(a - weight) - Math.abs(b - weight) || (weight > 500 ? b - a : a - b))[0];
  return pool.filter((f) => f.weight === w);
}

export interface FontChoice {
  fonts: EmbeddedFont[];
  /** Replacements and what no font covers, with counts. */
  report: Map<string, number>;
  /** Families that may not go where this does, and the free ones that stand for them. */
  replaced: { family: string; by: string | null }[];
  /** Families the text names first and that are nowhere at hand. */
  absent: string[];
  /** For a project: the fonts it leans on. */
  local: LocalFont[];
}

/**
 * The fonts a file must carry for its text. `own`: what the file embeds outside the part the
 * writer keeps, which the app does not replace. Families the file embeds itself are left to it.
 */
export function chooseFonts(doc: Doc, src: FontSource, own: EmbeddedFont[] = [], page?: PageSetup, to: FontsFor = 'file'): FontChoice {
  const may = (f: AppFace) => f.embeddable || to === 'project' || (to === 'print' && !!f.printable), absent = new Set<string>();
  const report = new Map<string, number>();
  const bump = (k: string, n = 1) => report.set(k, (report.get(k) ?? 0) + n);
  const ownFamilies = new Set(own.map((f) => f.family.toLowerCase()));
  const faceCache = new Map<string, AppFace[]>();
  const facesOf = (family: string) => {
    const k = family.toLowerCase();
    let f = faceCache.get(k);
    if (!f) faceCache.set(k, (f = src.faces(family)));
    return f;
  };
  /** The faces that will be embedded, by the family they are embedded as and the face, with the characters each must keep. */
  const chosen = new Map<string, { face: AppFace; as: string; chars: Set<number>; stand?: { weight: number; style: 'normal' | 'italic' } }>();
  // Asked for every letter of every style, and a book from Word may have tens of thousands of them: each is found once.
  const parsed = new Map<string | undefined, [number, number][]>();
  const rangesOf = (r: string | undefined) => parsed.get(r) ?? parsed.set(r, ranges(r)).get(r)!;
  const picks = new Map<AppFace[], Map<string, AppFace[]>>();
  const picked = (faces: AppFace[], weight: number, italic: boolean) => {
    const its = picks.get(faces) ?? picks.set(faces, new Map()).get(faces)!, k = `${weight}|${italic}`;
    return its.get(k) ?? its.set(k, pick(faces, weight, italic)).get(k)!;
  };
  const chains = new Map<string, { own1: string[]; chain: string[]; done: Set<number> }>();
  const ids = new Map<AppFace, number>();
  const idOf = (f: AppFace) => ids.get(f) ?? ids.set(f, ids.size).get(f)!;
  const substituted = new Map<string, string | null>();
  /**
   * A family that may not be embedded: free families stand for it, first those that the text
   * itself names after it, and then in the order the app gives them, each for the characters the ones before it do not cover (Hebrew in one,
   * Latin in another). What none covers is reported.
   */
  const standIn = (family: string, chars: Set<number>, weight: number, italic: boolean, after: string[]): AppFace[] => {
    const out: AppFace[] = [];
    let left = [...chars];
    const used: string[] = [];
    for (const sub of new Set([...after, ...src.substitutes])) {
      if (!left.length) break;
      const faces = picked(facesOf(sub), weight, italic).filter(may);
      const covered = left.filter((cp) => faces.some((f) => inRange(rangesOf(f.unicodeRange), cp) && f.covers(cp)));
      if (!covered.length) continue;
      out.push(...faces);
      used.push(sub);
      left = left.filter((cp) => !covered.includes(cp));
    }
    if (!substituted.has(family)) {
      substituted.set(family, used.join(', ') || null);
      bump(used.length ? `font ${family} may not be embedded: ${used.join(', ')} stand for it` : `font ${family} may not be embedded, and no free font covers its characters`);
    }
    if (left.length) bump('characters no font covers', left.length);
    return out;
  };

  for (const { style, chars } of usage(doc, page).values()) {
    const italic = style.fontStyle === 'italic';
    const font = JSON.stringify([style.fontFamily, style.fontWeight, italic]);
    let its = chains.get(font);
    if (!its) {
      // A family that is named twice is one: what comes after `own1` in the chain is told by its place.
      const own1 = style.fontFamily.filter((f, i, all) => !GENERIC.has(f.toLowerCase()) && all.findIndex((g) => g.toLowerCase() === f.toLowerCase()) === i);
      chains.set(font, (its = { own1, chain: [...own1, ...src.fallback].filter((f, i, all) => all.findIndex((g) => g.toLowerCase() === f.toLowerCase()) === i), done: new Set() }));
    }
    // Another style of the same font whose letters were all found: it adds nothing.
    const { own1, chain, done } = its;
    if (done.size && [...chars].every((cp) => done.has(cp))) continue;
    let stoodFor = false;
    // The chain in the file has no fallback family, and no other reader knows ours: a character
    // only a fallback has is embedded under the chain's first family, for that character alone.
    const first = own1[0];
    const named = first === undefined ? [] : ownFamilies.has(first.toLowerCase()) ? pick(own.filter((f) => f.family.toLowerCase() === first.toLowerCase()).map((f) => ({ ...f, covers: () => true, embeddable: true })), style.fontWeight, italic) : picked(facesOf(first), style.fontWeight, italic);
    const missing = new Set(chars);
    if (first !== undefined && !ownFamilies.has(first.toLowerCase()) && !facesOf(first).length) absent.add(first);
    for (const [at, family] of chain.entries()) {
      const spare = at >= own1.length && first !== undefined;
      if (!missing.size) break;
      if (ownFamilies.has(family.toLowerCase())) {
        // The file's own faces: the engine reads them first; what they cover is theirs.
        const mine = pick(own.map((f) => ({ ...f, covers: () => true, embeddable: true })).filter((f) => f.family.toLowerCase() === family.toLowerCase()), style.fontWeight, italic);
        for (const cp of [...missing]) if (mine.some((f) => inRange(rangesOf(f.unicodeRange), cp))) missing.delete(cp);
        continue;
      }
      const faces = picked(facesOf(family), style.fontWeight, italic);
      if (!faces.length) continue;
      const here = new Set([...missing].filter((cp) => faces.some((f) => inRange(rangesOf(f.unicodeRange), cp) && f.covers(cp))));
      if (!here.size) continue;
      for (const cp of here) missing.delete(cp);
      let use = faces;
      if (faces.some((f) => !may(f))) { use = standIn(family, here, style.fontWeight, italic, own1.slice(at + 1).filter((f) => !ownFamilies.has(f.toLowerCase()))); stoodFor = true; }
      for (const f of use) {
        const rs = rangesOf(f.unicodeRange);
        const keep = [...here].filter((cp) => inRange(rs, cp));
        // A part of a split family goes in when its range holds a character of the text, as the engine might pick it.
        if (!keep.length && f.unicodeRange) continue;
        // It is chosen where the family's own face of this weight is, so it is defined with that one's weight and style.
        const stand = spare ? { weight: named[0]?.weight ?? style.fontWeight, style: named[0]?.style ?? (italic ? 'italic' as const : 'normal' as const) } : undefined;
        const key = `${(spare ? first : family).toLowerCase()}|${idOf(f)}${stand ? `|${stand.weight}|${stand.style}` : ''}`;
        let c = chosen.get(key);
        if (!c) chosen.set(key, (c = { face: f, as: spare ? first : family, chars: new Set(), ...(stand ? { stand } : {}) }));
        for (const cp of keep) c.chars.add(cp);
      }
    }
    if (missing.size) bump('characters no font covers', missing.size);
    // The line's height above and below its baseline is that of the chain's first font (CSS 2.1, §10.8.1),
    // so that font goes in even when it draws none of the characters. The first font is the first with a space
    // (CSS Fonts 4, "first available font"): of a family in parts, the part that has it, though the text has none.
    const strut = own1.find((f) => ownFamilies.has(f.toLowerCase()) || facesOf(f).length);
    if (strut !== undefined && !ownFamilies.has(strut.toLowerCase())) {
      const faces = picked(facesOf(strut), style.fontWeight, italic).filter(may), at = strut.toLowerCase();
      const lead = faces.find((f) => inRange(rangesOf(f.unicodeRange), 0x20) && f.covers(0x20)), key = `${at}|${idOf(lead ?? faces[0])}`;
      if (lead ? !chosen.has(key) : faces.length && !faces.some((f) => chosen.has(`${at}|${idOf(f)}`))) chosen.set(key, { face: lead ?? faces[0], as: strut, chars: new Set() });
    }
    // What is counted, a letter with no font and one of a font that may not go in, is counted for each style.
    if (!missing.size && !stoodFor) for (const cp of chars) done.add(cp);
  }

  // In the library's order, so that where two parts of a family cover a character the same one wins.
  const order = new Map<AppFace, number>();
  let n = 0;
  for (const family of new Set([...chosen.values()].flatMap((c) => [c.as, c.face.family]))) for (const f of facesOf(family)) if (!order.has(f)) order.set(f, n++);
  // A project gives a family whole or leans on it whole; what the app itself adds to a chain it adds again.
  const leans = new Map<string, LocalFont>();
  if (to === 'project') for (const { face: f, as } of chosen.values()) if (!f.embeddable) leans.set(`${as}|${f.weight}|${f.style}`, { family: as, weight: f.weight, style: f.style, ...(f.version ? { version: f.version } : {}), ...(f.mark ? { mark: f.mark } : {}) });
  const leant = new Set([...leans.values()].map((f) => f.family.toLowerCase()));
  const fonts = [...chosen.values()].filter((c) => to !== 'project' || (!c.stand && !leant.has(c.as.toLowerCase()))).sort((a, b) => +!!a.stand - +!!b.stand || (order.get(a.face) ?? 0) - (order.get(b.face) ?? 0)).map(({ face: f, as, chars, stand }) => {
    // A stand-in is embedded under the name of the family it stands for, with its own weight and style.
    const range = stand ? rangeOf(chars) : f.unicodeRange;
    const e: EmbeddedFont = { family: as, weight: f.weight, style: f.style, ...stand, ...(range ? { unicodeRange: range } : {}), ...(f.sizeAdjust ? { sizeAdjust: f.sizeAdjust } : {}), data: f.data, format: f.format };
    return src.forEmbedding && e.format === 'woff2' ? { ...src.forEmbedding(e), family: e.family, weight: e.weight, style: e.style, unicodeRange: e.unicodeRange, ...(e.sizeAdjust ? { sizeAdjust: e.sizeAdjust } : {}) } : e;
  });
  return { fonts, report, replaced: [...substituted].map(([family, by]) => ({ family, by })), absent: [...absent], local: [...leans.values()] };
}

/** Characters as a unicode-range. */
function rangeOf(chars: Set<number>): string {
  const out: [number, number][] = [];
  for (const cp of [...chars].sort((a, b) => a - b)) { const last = out[out.length - 1]; if (last && last[1] === cp - 1) last[1] = cp; else out.push([cp, cp]); }
  const hex = (n: number) => n.toString(16).toUpperCase();
  return out.map(([a, b]) => (a === b ? `U+${hex(a)}` : `U+${hex(a)}-${hex(b)}`)).join(', ');
}

/** What the sheet of fonts a save embeds starts with (write.ts), so that the next save puts its own in its place. */
export const FONTS_NOTE = '/*pagehtml:fonts*/';
/** What a file embeds outside that sheet: its own fonts. */
export function ownFonts(tree: SourceTree | undefined): EmbeddedFont[] {
  return tree?.ownFonts ?? [];
}

/** The tree most blocks of a document came from. */
export function treeOf(doc: Doc): SourceTree | undefined {
  for (const b of doc.blocks) if (b.source) return b.source.tree;
  return undefined;
}
