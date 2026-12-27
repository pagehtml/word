// An equation: a `math` element inside the text, MathML Core. This
// is its tree, read from the file and written to it. How it is set is the layout's (math.ts there);
// the short way of typing one, a part of TeX, is tex.ts.

export interface MathEl { tag: string; attrs?: Record<string, string>; /** A token's text. */ text?: string; kids: MathEl[] }

/** The elements the format has. */
export const MATH_TAGS = new Set(['math', 'mrow', 'mi', 'mn', 'mo', 'mtext', 'ms', 'mspace', 'mfrac', 'msqrt', 'mroot', 'msub', 'msup', 'msubsup', 'munder', 'mover', 'munderover', 'mmultiscripts', 'mprescripts',
  'mtable', 'mtr', 'mtd', 'mstyle', 'mpadded', 'mphantom', 'menclose', 'merror', 'semantics', 'annotation', 'annotation-xml']);
export const MATH_TOKENS = new Set(['mi', 'mn', 'mo', 'mtext', 'ms']);
/** What may be said on them; the rest is dropped with a report. */
const ATTRS = new Set(['display', 'displaystyle', 'scriptlevel', 'mathvariant', 'form', 'stretchy', 'symmetric', 'largeop', 'movablelimits', 'lspace', 'rspace', 'minsize', 'maxsize', 'accent', 'accentunder', 'linethickness', 'width', 'height', 'depth', 'voffset',
  'columnalign', 'notation', 'alttext', 'encoding', 'xmlns', 'dir']);

export interface MathNode { nodeName?: string; tagName?: string; value?: string; attrs?: { name: string; value: string }[]; childNodes?: MathNode[] }

/** The tree of a `math` element of the file. `lose` hears what the format does not have. */
export function readMath(node: MathNode, lose: (what: string) => void = () => {}): MathEl {
  const tag = node.tagName!, attrs = Object.fromEntries((node.attrs ?? []).filter((a) => ATTRS.has(a.name) || (lose(`${a.name} on ${tag}`), false)).map((a) => [a.name, a.value]));
  const out: MathEl = { tag, kids: [], ...(Object.keys(attrs).length ? { attrs } : {}) };
  if (MATH_TOKENS.has(tag)) { out.text = textIn(node).replace(/[ \t\n\r]+/g, ' ').replace(/^ | $/g, ''); return out; }
  for (const c of node.childNodes ?? []) {
    if (!c.tagName) { if (c.value?.trim() && c.nodeName === '#text') out.kids.push({ tag: 'mtext', text: c.value.trim(), kids: [] }); continue; }
    if (/^annotation/.test(c.tagName)) { if (c.tagName === 'annotation') out.kids.push({ tag: 'annotation', kids: [], text: textIn(c), attrs: { encoding: c.attrs?.find((a) => a.name === 'encoding')?.value ?? '' } }); continue; }
    if (!MATH_TAGS.has(c.tagName)) { lose(c.tagName); out.kids.push({ ...readMath(c, lose), tag: 'mrow' }); continue; }
    out.kids.push(readMath(c, lose));
  }
  return out;
}
const textIn = (n: MathNode): string => (n.childNodes ?? []).map((c) => (c.tagName ? textIn(c) : c.nodeName === '#text' ? c.value ?? '' : '')).join('');

const esc = (t: string) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\u00a0/g, '&nbsp;');
/** As it is written in the file. */
export function mathHtml(m: MathEl): string {
  const attrs = Object.entries(m.attrs ?? {}).map(([k, v]) => ` ${k}="${esc(v).replace(/"/g, '&quot;')}"`).join('');
  return `<${m.tag}${attrs}>${m.text !== undefined ? esc(m.text) : m.kids.map(mathHtml).join('')}</${m.tag}>`;
}

/** Its words in a line, for one who does not see it and for a search. */
export function mathWords(m: MathEl): string {
  if (m.text !== undefined) return m.tag === 'annotation' ? '' : m.text.replace(/[\u2061-\u2064]/g, '');
  const k = m.kids.map(mathWords), group = (t: string) => ([...t].length > 1 ? `(${t})` : t);
  switch (m.tag) {
    case 'mfrac': return `${group(k[0] ?? '')}/${group(k[1] ?? '')}`;
    case 'msqrt': return `√${group(k.join(''))}`;
    case 'mroot': return `${k[1] ?? ''}√${group(k[0] ?? '')}`;
    case 'msub': case 'munder': return `${k[0] ?? ''}_${group(k[1] ?? '')}`;
    case 'msup': return `${k[0] ?? ''}^${group(k[1] ?? '')}`;
    case 'mover': return m.attrs?.accent === 'true' ? `${k[0] ?? ''}${k[1] ?? ''}` : `${k[0] ?? ''}^${group(k[1] ?? '')}`;
    case 'msubsup': case 'munderover': return `${k[0] ?? ''}_${group(k[1] ?? '')}^${group(k[2] ?? '')}`;
    case 'mtable': return `[${k.join('; ')}]`;
    case 'mtr': return k.join(', ');
    default: return k.join('');
  }
}

export const token = (tag: 'mi' | 'mn' | 'mo' | 'mtext', text: string, attrs?: Record<string, string>): MathEl => ({ tag, text, kids: [], ...(attrs && Object.keys(attrs).length ? { attrs } : {}) });
export const el = (tag: string, kids: MathEl[], attrs?: Record<string, string>): MathEl => ({ tag, kids, ...(attrs && Object.keys(attrs).length ? { attrs } : {}) });
/** One element for several: a row, or the only one. */
export const row = (kids: MathEl[]): MathEl => (kids.length === 1 ? kids[0] : el('mrow', kids));

// ---- Letters of a kind -------------------------------------------------------------------

export type Variant = 'normal' | 'bold' | 'italic' | 'bold-italic' | 'script' | 'bold-script' | 'fraktur' | 'bold-fraktur' | 'double-struck' | 'sans-serif' | 'bold-sans-serif' | 'sans-serif-italic' | 'sans-serif-bold-italic' | 'monospace';
/** Where the capitals, the small letters, the digits, and the Greek of a kind begin (Unicode, Mathematical Alphanumeric Symbols). */
const KINDS: Record<Exclude<Variant, 'normal'>, [number, number, number, number, number]> = {
  bold: [0x1d400, 0x1d41a, 0x1d7ce, 0x1d6a8, 0x1d6c2], italic: [0x1d434, 0x1d44e, 0, 0x1d6e2, 0x1d6fc], 'bold-italic': [0x1d468, 0x1d482, 0, 0x1d71c, 0x1d736],
  script: [0x1d49c, 0x1d4b6, 0, 0, 0], 'bold-script': [0x1d4d0, 0x1d4ea, 0, 0, 0], fraktur: [0x1d504, 0x1d51e, 0, 0, 0], 'double-struck': [0x1d538, 0x1d552, 0x1d7d8, 0, 0], 'bold-fraktur': [0x1d56c, 0x1d586, 0, 0, 0],
  'sans-serif': [0x1d5a0, 0x1d5ba, 0x1d7e2, 0, 0], 'bold-sans-serif': [0x1d5d4, 0x1d5ee, 0x1d7ec, 0x1d756, 0x1d770], 'sans-serif-italic': [0x1d608, 0x1d622, 0, 0, 0], 'sans-serif-bold-italic': [0x1d63c, 0x1d656, 0, 0x1d790, 0x1d7aa], monospace: [0x1d670, 0x1d68a, 0x1d7f6, 0, 0],
};
/** The ones Unicode had before, elsewhere. */
const ELSEWHERE: Record<number, number> = { 0x1d455: 0x210e, 0x1d49d: 0x212c, 0x1d4a0: 0x2130, 0x1d4a1: 0x2131, 0x1d4a3: 0x210b, 0x1d4a4: 0x2110, 0x1d4a7: 0x2112, 0x1d4a8: 0x2133, 0x1d4ad: 0x211b, 0x1d4ba: 0x212f, 0x1d4bc: 0x210a, 0x1d4c4: 0x2134,
  0x1d506: 0x212d, 0x1d50b: 0x210c, 0x1d50c: 0x2111, 0x1d515: 0x211c, 0x1d51d: 0x2128, 0x1d53a: 0x2102, 0x1d53f: 0x210d, 0x1d545: 0x2115, 0x1d547: 0x2119, 0x1d548: 0x211a, 0x1d549: 0x211d, 0x1d551: 0x2124 };
const GREEK_MORE = [0x2202, 0x3f5, 0x3d1, 0x3f0, 0x3d5, 0x3f1, 0x3d6];
function styledChar(cp: number, kind: Variant): number {
  if (kind === 'normal') return cp;
  const [A, a, zero, Al, al] = KINDS[kind], at = (n: number) => ELSEWHERE[n] ?? n;
  if (cp >= 0x41 && cp <= 0x5a) return at(A + cp - 0x41);
  if (cp >= 0x61 && cp <= 0x7a) return at(a + cp - 0x61);
  if (zero && cp >= 0x30 && cp <= 0x39) return zero + cp - 0x30;
  if (Al && cp >= 0x391 && cp <= 0x3a9) return Al + cp - 0x391;
  if (al && cp >= 0x3b1 && cp <= 0x3c9) return al + cp - 0x3b1;
  if (al && GREEK_MORE.includes(cp)) return al + 25 + GREEK_MORE.indexOf(cp);
  if (kind === 'italic') { if (cp === 0x131) return 0x1d6a4; if (cp === 0x237) return 0x1d6a5; }
  return cp;
}
export const styledText = (t: string, kind: Variant) => [...t].map((c) => String.fromCodePoint(styledChar(c.codePointAt(0)!, kind))).join('');
let plain: Map<number, { cp: number; kind: Variant }> | undefined;
/** A letter of a kind as the plain letter and its kind; null: a character of no kind. */
export function plainLetter(cp: number): { cp: number; kind: Variant } | null {
  if (!plain) {
    plain = new Map();
    const from = [...Array.from({ length: 26 }, (_, i) => 0x41 + i), ...Array.from({ length: 26 }, (_, i) => 0x61 + i), ...Array.from({ length: 10 }, (_, i) => 0x30 + i), ...Array.from({ length: 25 }, (_, i) => 0x391 + i), ...Array.from({ length: 25 }, (_, i) => 0x3b1 + i), ...GREEK_MORE];
    for (const kind of Object.keys(KINDS) as Variant[]) for (const c of from) { const to = styledChar(c, kind); if (to !== c && !plain.has(to)) plain.set(to, { cp: c, kind }); }
  }
  return plain.get(cp) ?? null;
}

/** It is set as an equation on a line of its own. */
export const isDisplay = (m: MathEl): boolean => (m.attrs?.displaystyle !== undefined ? m.attrs.displaystyle === 'true' : m.attrs?.display === 'block');
