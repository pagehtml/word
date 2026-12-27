// What a run may say of its letters past font, size and color: capitals,
// the width of the letters, how far they are raised, a frame around words, and lines of other
// kinds. A property that says nothing is left out of the style object, so equal looks have one key.
import type { Computed } from './style';

/** The properties, each undefined when nothing is said. */
export interface LetterLook {
  /** `text-transform: uppercase`, or `font-variant-caps: small-caps`: lower-case letters as capitals of SMALL_CAPS of the size. */
  caps?: 'upper' | 'small';
  /** `--pagehtml-letter-width`: the width of every glyph, as a share of the font's own. */
  stretch?: number;
  /** `vertical-align: <length>` in px, up from where the text around it stands. */
  rise?: number;
  /** `outline`: a line around the words, which takes no room: `1px solid #000`. */
  outline?: string;
  /** `text-shadow`: each as `x y blur color`, lengths in px, the first on top. */
  shadow?: string;
  /** `-webkit-text-stroke`: a line along the letters' edges, half of it outside: `0.75px #000`. */
  stroke?: string;
  /** `font-variant-ligatures`, when not `normal`: `none`, or its words in the order of the standard. */
  joins?: string;
  /** `font-variant-numeric`: `oldstyle-nums`, `tabular-nums` and the two against them. */
  figures?: string;
  /** `font-feature-settings`, of the font's stylistic sets alone: `"ss01", "ss04"`. */
  sets?: string;
  /** `text-emphasis-style`: a mark at every letter; and that it is under it. */
  marks?: EmphasisMark; marksUnder?: true;
}
export type EmphasisMark = 'dot' | 'circle' | 'sesame';
export const LETTER_PROPS = ['caps', 'stretch', 'rise', 'outline', 'shadow', 'stroke', 'joins', 'figures', 'sets', 'marks', 'marksUnder'] as const;

/** The size of a small capital against the font's. */
export const SMALL_CAPS = 0.8;

const num = (n: number) => String(+n.toFixed(4));

/** What of a style's letters is said, with nothing for what is not. */
export function letterLook(c: LetterLook): LetterLook {
  const out: LetterLook = {};
  if (c.caps) out.caps = c.caps;
  if (c.stretch !== undefined && c.stretch !== 1) out.stretch = c.stretch;
  if (c.rise) out.rise = c.rise;
  if (c.outline) out.outline = c.outline;
  if (c.shadow) out.shadow = c.shadow;
  if (c.stroke) out.stroke = c.stroke;
  if (c.joins) out.joins = c.joins;
  if (c.figures) out.figures = c.figures;
  if (c.sets) out.sets = c.sets;
  if (c.marks) { out.marks = c.marks; if (c.marksUnder) out.marksUnder = true; }
  return out;
}
const NEWER = ['joins', 'figures', 'sets', 'marks', 'marksUnder'] as const;
export const letterKey = (c: LetterLook) => { const l = letterLook(c); return LETTER_PROPS.some((k) => l[k] !== undefined) ? `|${l.caps ?? ''}|${l.stretch === undefined ? '' : num(l.stretch)}|${l.rise === undefined ? '' : num(l.rise)}|${l.outline ?? ''}${l.shadow || l.stroke ? `|${l.shadow ?? ''}|${l.stroke ?? ''}` : ''}${NEWER.some((k) => l[k]) ? `|${NEWER.map((k) => l[k] ?? '').join('|')}` : ''}` : ''; };
export const sameLetter = (a: LetterLook, b: LetterLook, k: (typeof LETTER_PROPS)[number]) => { const x = letterLook(a)[k], y = letterLook(b)[k]; return x === y || (typeof x === 'number' && typeof y === 'number' && num(x) === num(y)); };

/** A block's own look, with what only words inside it can have put back: it is not raised, and not framed. */
export const onLine = <T extends Computed>(c: T): T => ({ ...c, verticalAlign: 'baseline', rise: 0, outline: undefined });

export const LETTER_CSS: Record<(typeof LETTER_PROPS)[number], (s: LetterLook) => string[]> = {
  caps: (s) => [`text-transform: ${s.caps === 'upper' ? 'uppercase' : 'none'}`, `font-variant-caps: ${s.caps === 'small' ? 'small-caps' : 'normal'}`],
  stretch: (s) => [`--pagehtml-letter-width: ${s.stretch ? num(s.stretch * 100) : 100}%`],
  rise: (s) => [`vertical-align: ${s.rise ? `${num(s.rise)}px` : 'baseline'}`],
  outline: (s) => [`outline: ${s.outline ?? 'none'}`],
  shadow: (s) => [`text-shadow: ${s.shadow ?? 'none'}`],
  stroke: (s) => [`-webkit-text-stroke: ${s.stroke ?? '0'}`],
  joins: (s) => [`font-variant-ligatures: ${s.joins ?? 'normal'}`],
  figures: (s) => [`font-variant-numeric: ${s.figures ?? 'normal'}`],
  sets: (s) => [`font-feature-settings: ${s.sets ?? 'normal'}`],
  marks: (s) => [`text-emphasis-style: ${s.marks ? MARK_CSS[s.marks] : 'none'}`],
  marksUnder: (s) => [`text-emphasis-position: ${s.marksUnder ? 'under' : 'over'} right`],
};
const MARK_CSS: Record<EmphasisMark, string> = { dot: 'dot', circle: 'open circle', sesame: 'sesame' };

/** The words of a property in the order they are kept, one of each pair at most; '' for `normal`, null for what is not said here. */
const wordsOf = (pairs: readonly (readonly string[])[]) => (v: string): string | null => {
  const ts = v.trim().toLowerCase().split(/\s+/);
  if (ts.length === 1 && ts[0] === 'normal') return '';
  const at = pairs.map((p) => ts.filter((t) => p.includes(t)));
  return at.some((x) => x.length > 1) || at.flat().length !== ts.length ? null : at.flat().join(' ');
};
const ligatures = wordsOf([['common-ligatures', 'no-common-ligatures'], ['discretionary-ligatures', 'no-discretionary-ligatures'], ['historical-ligatures', 'no-historical-ligatures'], ['contextual', 'no-contextual']]);
export const joinsOf = (v: string): string | null => (v.trim().toLowerCase() === 'none' ? 'none' : ligatures(v));
export const figuresOf = wordsOf([['lining-nums', 'oldstyle-nums'], ['proportional-nums', 'tabular-nums']]);
/** Stylistic sets of a font, and nothing else of its features: the rest have properties of their own. */
export function setsOf(v: string): string | null {
  if (v.trim() === 'normal') return '';
  const out: string[] = [];
  for (const t of v.split(',')) { const m = /^\s*(["'])(ss(?:0[1-9]|1\d|20))\1(?:\s+(1|on|0|off))?\s*$/.exec(t); if (!m) return null; if (m[3] !== '0' && m[3] !== 'off') out.push(`"${m[2]}"`); }
  return [...new Set(out)].sort().join(', ');
}
export function marksOf(v: string): EmphasisMark | '' | null {
  const ts = v.trim().toLowerCase().split(/\s+/), open = ts.includes('open'), kind = ts.filter((t) => t !== 'open' && t !== 'filled');
  if (kind.length !== 1 || ts.length > 2) return null;
  if (kind[0] === 'none') return ts.length === 1 ? '' : null;
  return kind[0] === 'circle' ? (open ? 'circle' : null) : (kind[0] === 'dot' || kind[0] === 'sesame') && !open ? (kind[0] as EmphasisMark) : null;
}

/** What the engine asks of the font for a look, as OpenType features. */
export function featuresOf(s: Pick<LetterLook, 'joins' | 'figures' | 'sets'>): string[] {
  const j = s.joins ?? '', says = (w: string) => (j === 'none' ? false : new RegExp(`(^| )${w}`).test(j) ? true : new RegExp(`(^| )no-${w}`).test(j) ? false : undefined);
  const put = (v: boolean | undefined, ...tags: string[]) => (v === undefined ? [] : tags.map((t) => (v ? '+' : '-') + t)), f = s.figures ?? '';
  return [
    ...put(says('common'), 'liga', 'clig'), ...put(says('discretionary'), 'dlig'), ...put(says('historical'), 'hlig'), ...put(says('contextual'), 'calt'),
    ...(['lining-nums:lnum', 'oldstyle-nums:onum', 'proportional-nums:pnum', 'tabular-nums:tnum'].map((x) => x.split(':')).filter(([w]) => f.includes(w)).map(([, t]) => `+${t}`)),
    ...(s.sets ? s.sets.split(', ').map((t) => `+${t.slice(1, -1)}`) : []),
  ];
}

const COMMAS = /,(?![^(]*\))/, SPACES = /\s+(?![^(]*\))/;
/** `text-shadow` as it is kept; '' for none, null for what is not one. */
export function shadowOf(v: string, len: (v: string) => number | null): string | null {
  if (v === 'none') return '';
  const out: string[] = [];
  for (const one of v.split(COMMAS)) {
    const at: number[] = [], colors: string[] = [];
    for (const t of one.trim().split(SPACES)) { if (/^[-+.\d]/.test(t)) { const l = len(t); if (l === null) return null; at.push(l); } else colors.push(t); }
    if (at.length < 2 || at.length > 3 || colors.length > 1 || (at[2] ?? 0) < 0) return null;
    out.push(`${num(at[0])}px ${num(at[1])}px ${num(at[2] ?? 0)}px ${colors[0] ?? 'currentcolor'}`);
  }
  return out.join(', ');
}
export interface Shadow { x: number; y: number; blur: number; color: string }
export const shadowsOf = (s: string | undefined): Shadow[] => (s ? s.split(COMMAS).map((t) => { const m = /^\s*(\S+)px (\S+)px (\S+)px (.+)$/.exec(t)!; return { x: +m[1], y: +m[2], blur: +m[3], color: m[4] }; }) : []);
/** `-webkit-text-stroke` as it is kept; '' for none, null for what is not one. */
export function strokeOf(v: string, len: (v: string) => number | null): string | null {
  let width = 0, color = 'currentcolor';
  for (const t of v.trim().split(SPACES)) { if (/^[-+.\d]/.test(t)) { const l = len(t); if (l === null || l < 0) return null; width = l; } else color = t; }
  return width ? `${num(width)}px ${color}` : '';
}

// Lines.

export const LINE_STYLES = ['solid', 'double', 'dotted', 'dashed', 'wavy'] as const;
export interface TextLine {
  line: 'underline' | 'line-through';
  /** Missing: solid. */
  style?: (typeof LINE_STYLES)[number];
  /** Missing: the text's own. */
  color?: string;
  /** The line's thickness against the font's size; missing: the font's. */
  thick?: number;
  /** Under words only, not under the spaces between them (`text-decoration-skip-spaces: all`). */
  words?: true;
}
const JOIN = ' + ', PLAIN_BOTH = 'underline line-through';

/** A style's `textDecoration`: its lines, each as CSS says it, `none` when there are none. */
export function writeLines(lines: readonly TextLine[]): string {
  const out = (['underline', 'line-through'] as const).flatMap((k) => lines.filter((l) => l.line === k).slice(-1)).map(lineText).join(JOIN) || 'none';
  return out === `underline${JOIN}line-through` ? PLAIN_BOTH : out;
}
const lineText = (l: TextLine) => [l.line, l.words && 'words', l.style && l.style !== 'solid' && l.style, l.thick && `${num(l.thick)}em`, l.color].filter(Boolean).join(' ');

const parsed = new Map<string, readonly TextLine[]>();
export function linesOf(d: string): readonly TextLine[] {
  if (d === 'none') return [];
  let out = parsed.get(d);
  if (!out) {
    // `underline line-through` with no more said of either is one word after the other.
    const parts = d === PLAIN_BOTH ? ['underline', 'line-through'] : d.split(JOIN);
    parsed.set(d, (out = parts.map((p) => {
      const m = /^(underline|line-through)( words)?(?: (double|dotted|dashed|wavy))?(?: ([\d.]+)em)?(?: (.+))?$/.exec(p)!;
      return { line: m[1] as TextLine['line'], ...(m[2] ? { words: true as const } : {}), ...(m[3] ? { style: m[3] as TextLine['style'] } : {}), ...(m[4] ? { thick: +m[4] } : {}), ...(m[5] ? { color: m[5] } : {}) };
    })));
  }
  return out;
}
const kind = (l: TextLine) => lineText({ ...l, line: 'underline' });
/** The lines are of one kind, so one element may say them all. */
export const oneKind = (d: string) => new Set(linesOf(d).map(kind)).size < 2;

/** Lines as declarations, all in the look of the first: lines of two kinds take an element each. */
export function linesCss(lines: readonly TextLine[]): string[] {
  if (!lines.length) return ['text-decoration: none'];
  const [l] = lines;
  return [
    `text-decoration: ${[...lines.map((x) => x.line), l.style && l.style !== 'solid' && l.style, l.color].filter(Boolean).join(' ')}`,
    ...(l.thick ? [`text-decoration-thickness: ${num(l.thick)}em`] : []),
    ...(l.words ? ['text-decoration-skip-spaces: all'] : []),
  ];
}

/** `text-decoration` as it is being read: the shorthand and its parts. */
export interface Decorating { line: string[]; style?: TextLine['style']; color?: string; thick?: number; words?: true }
/** One declaration of it; false when it says what the format does not have. `em`: a length against the font's size. */
export function decorate(d: Decorating, property: string, v: string, em: (v: string) => number | null): boolean {
  const LINES = ['underline', 'line-through'], isStyle = (t: string) => (LINE_STYLES as readonly string[]).includes(t);
  const thick = (t: string) => { if (t === 'auto' || t === 'from-font') { delete d.thick; return true; } const n = em(t); if (n === null || n < 0) return false; if (n) d.thick = n; return true; };
  const color = (t: string) => { if (/^currentcolor$/i.test(t)) delete d.color; else d.color = t; };
  const lines = (ts: string[]) => { d.line = ts.filter((t) => LINES.includes(t)); return ts.every((t) => t === 'none' || LINES.includes(t)); };
  switch (property) {
    case 'text-decoration-line': return lines(v.split(/\s+/));
    case 'text-decoration-style': if (!isStyle(v)) return false; d.style = v as TextLine['style']; return true;
    case 'text-decoration-color': color(v); return true;
    case 'text-decoration-thickness': return thick(v);
    case 'text-decoration-skip-spaces': if (v === 'all') d.words = true; else delete d.words; return v === 'all' || v === 'none';
    default: {
      // The shorthand puts back what it does not name.
      delete d.style; delete d.color; delete d.thick;
      let ok = true;
      const words: string[] = [];
      for (const t of v.split(/\s+(?![^(]*\))/)) {
        if (t === 'none' || LINES.includes(t) || t === 'overline' || t === 'blink') words.push(t);
        else if (isStyle(t)) d.style = t as TextLine['style'];
        else if (/^[\d.]/.test(t) || t === 'auto' || t === 'from-font') ok = thick(t) && ok;
        else color(t);
      }
      return lines(words) && ok;
    }
  }
}
/** An element's lines go on under what is in it, whatever that says of its own (CSS Text Decoration 3, §2.1); of two of one kind the inner one is drawn. */
export function decorated(around: string, d: Decorating): string {
  const { line, ...look } = d;
  return line.length ? writeLines([...linesOf(around), ...line.map((l) => ({ line: l as TextLine['line'], ...look }))]) : around;
}

/** What an element shows of the letters around it without inheriting it: how far it is raised with them, and the frame it stands in. */
export function carriedLetters(c: Computed, around: Computed): Computed {
  if (around.rise) c = { ...c, rise: c.rise + around.rise };
  if (around.outline && !c.outline) c = { ...c, outline: around.outline };
  return c;
}

/** What is drawn of a text, and where in it each of its characters comes from. `small`: the characters drawn as small capitals. */
export interface DrawnText { text: string; at?: number[]; small?: boolean[] }
const LOWER = /\p{Lowercase}/u;
export function drawnText(text: string, style: { caps?: 'upper' | 'small'; lang?: string }): DrawnText {
  if (!style.caps || !LOWER.test(text)) return { text };
  let out = '', plain = true;
  const at: number[] = [], small: boolean[] = [];
  for (let i = 0; i < text.length;) {
    const ch = String.fromCodePoint(text.codePointAt(i)!), up = LOWER.test(ch) ? ch.toLocaleUpperCase(style.lang || undefined) : ch;
    for (let k = 0; k < up.length; k++) { at.push(i + Math.min(k, ch.length - 1)); small.push(up !== ch); }
    if (up.length !== ch.length) plain = false;
    out += up;
    i += ch.length;
  }
  return { text: out, ...(plain ? {} : { at }), ...(style.caps === 'small' && small.includes(true) ? { small } : {}) };
}
