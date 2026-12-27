// CSS for the file format only: rules, selectors and declarations, parsed by
// us rather than by a browser, so the engine runs the same in node and in a page. What
// the profile does not list is kept out and reported, never guessed at.

import { pastString, seek, splitCss, uncommented, unquote } from './cssstring';

export interface Declaration { property: string; value: string; important: boolean }

export interface Rule {
  selectors: Selector[];
  declarations: Declaration[];
  /** Source order, for the cascade. */
  order: number;
}

export interface PageRule {
  /** What follows `@page`: '', ':first', ':left', ':right', or a combination. */
  pseudo: string;
  declarations: Declaration[];
  /** Margin boxes (`@top-left { … }`), in order. */
  boxes: { name: string; declarations: Declaration[] }[];
}

export interface Stylesheet {
  rules: Rule[];
  pages: PageRule[];
  /** Families declared by @font-face, with their descriptors. */
  fontFaces: Record<string, string>[];
  /** What was skipped: at-rules, selectors or properties outside the profile, with counts. */
  report: Map<string, number>;
}

/** One compound selector: tag, id, classes, attributes and pseudo-classes, all of which must match. */
export interface Compound {
  tag?: string;
  id?: string;
  classes: string[];
  attrs: { name: string; op?: '=' | '*=' | '^=' | '$=' | '~=' | '|='; value?: string }[];
  firstChild?: boolean;
  lastChild?: boolean;
  /** `:nth-child(an+b)`. */
  nth?: [number, number];
  not: Compound[];
}

/** Compounds right to left, each with the combinator that joins it to the one on its left. */
export interface Selector {
  parts: { compound: Compound; combinator: ' ' | '>' | '+' | '~' | '' }[];
  specificity: number;
  /** It names the `::marker` of what it matches. */
  marker?: true;
}

/** Where in the text things stand, for whoever has to say it (check.ts): declarations and page rules, and what was left out. */
export interface Places { of: Map<object, number>; out: [key: string, at: number][] }


/** Text between matching braces starting at `open` (which must be '{'); returns [inner, index after '}']. */
function block(css: string, open: number): [string, number] {
  let depth = 0;
  for (let i = open; i < css.length; i++) {
    const c = css[i];
    if (c === '"' || c === "'") { i = pastString(css, i) - 1; continue; }
    if (c === '{') depth++;
    else if (c === '}' && --depth === 0) return [css.slice(open + 1, i), i + 1];
  }
  return [css.slice(open + 1), css.length];
}

export function parseDeclarations(text: string, places?: Places, from = 0): Declaration[] {
  const out: Declaration[] = [];
  // Split on ';' outside quotes and parentheses (data: URLs hold ';').
  let depth = 0, start = 0;
  const parts: string[] = [], starts: number[] = [];
  for (let i = 0; i <= text.length; i++) {
    const c = text[i];
    if (c === '"' || c === "'") { i = pastString(text, i) - 1; continue; }
    if (c === '(') depth++;
    else if (c === ')') depth--;
    else if ((c === ';' && depth === 0) || i === text.length) { parts.push(text.slice(start, i)); starts.push(start); start = i + 1; }
  }
  for (const [k, part] of parts.entries()) {
    const colon = part.indexOf(':');
    if (colon < 0) continue;
    const property = part.slice(0, colon).trim().toLowerCase();
    let value = part.slice(colon + 1).trim();
    const important = /!\s*important\s*$/i.test(value);
    if (important) value = value.replace(/!\s*important\s*$/i, '').trim();
    if (!property || !value) continue;
    const d = { property, value, important };
    out.push(d);
    places?.of.set(d, from + starts[k] + part.length - part.trimStart().length);
  }
  return out;
}

export function parseStylesheet(css: string, places?: Places): Stylesheet {
  const sheet: Stylesheet = { rules: [], pages: [], fontFaces: [], report: new Map() };
  // A comment becomes as many spaces for whoever asks where things stand.
  css = places ? uncommented(css, true) : uncommented(css);
  let i = 0, order = 0;
  const bump = (_: Map<string, number>, key: string, at: number) => { sheet.report.set(key, (sheet.report.get(key) ?? 0) + 1); places?.out.push([key, at]); };
  while (i < css.length) {
    const open = seek(css, i, '{');
    // An at-rule with no block (`@import url(x);`) ends at its semicolon, and the rule after it is a rule.
    const at = css.slice(i, open < 0 ? css.length : open).match(/^(?:\s|<!--|-->)*@([\w-]+)(?:"(?:[^"\\]|\\[^])*"|'(?:[^'\\]|\\[^])*'|\([^)]*\)|[^;"'(])*;/);
    if (at) { bump(sheet.report, `@${at[1]}`, i + at[0].indexOf('@')); i += at[0].length; continue; }
    if (open < 0) break;
    // `<!--` and `-->` around a stylesheet (old HTML, Word) are ignored at its top level (CSS Syntax §5.4.1).
    const prelude = css.slice(i, open).replace(/<!--|-->/g, '').trim();
    const [inner, next] = block(css, open), start = i + css.slice(i, open).search(/\S|$/);
    i = next;
    if (prelude.startsWith('@')) {
      const name = prelude.match(/^@([\w-]+)/)?.[1] ?? '';
      if (name === 'page') {
        const pseudo = prelude.slice(5).trim();
        const boxes: PageRule['boxes'] = [];
        let own = '', j = 0;
        while (j < inner.length) {
          const at = seek(inner, j, '@');
          if (at < 0) { own += inner.slice(j); break; }
          const brace = seek(inner, at, '{');
          if (brace < 0) { own += inner.slice(j); break; }
          own += inner.slice(j, at);
          const pad = own.length;
          const [body, after] = block(inner, brace);
          const box = { name: inner.slice(at + 1, brace).trim().replace(/\s+/g, ' ').toLowerCase(), declarations: parseDeclarations(body, places, open + brace + 2) };
          places?.of.set(box, open + 1 + at);
          boxes.push(box);
          j = after;
          own = own.slice(0, pad) + ' '.repeat(after - pad);
        }
        const page = { pseudo, declarations: parseDeclarations(own, places, open + 1), boxes };
        places?.of.set(page, start);
        sheet.pages.push(page);
      } else if (name === 'font-face') {
        const face: Record<string, string> = {};
        for (const d of parseDeclarations(inner)) face[d.property] = d.value;
        places?.of.set(face, start);
        sheet.fontFaces.push(face);
      } else if (/^@media\s+print$/i.test(prelude)) {
        // How a program with no renderer of the format prints it.
      } else if (!/^@supports\s+not\s*\(\s*position\s*:\s*running\([\w-]+\)\s*\)$/.test(prelude)) {
        // What hides a running head where a browser does not know one is not for this reader.
        bump(sheet.report, `@${name}`, start);
      }
      continue;
    }
    const declarations = parseDeclarations(inner, places, open + 1);
    // The theme (theme.ts): names and nothing else.
    if (/^:root$/i.test(prelude)) { for (const d of declarations) if (!d.property.startsWith('--')) bump(sheet.report, `:root ${d.property}`, places?.of.get(d) ?? start); continue; }
    const selectors: Selector[] = [];
    for (const s of splitCss(prelude, ',')) {
      const sel = parseSelector(s.trim());
      if (sel) selectors.push(sel);
      else bump(sheet.report, `selector ${s.trim()}`, start + Math.max(0, css.slice(start, open).indexOf(s.trim())));
    }
    if (selectors.length) sheet.rules.push({ selectors, declarations, order: order++ });
  }
  return sheet;
}

// A name may be in any script (CSS Syntax 3, "non-ASCII ident code point"): a style from Word is called כותרת-1.
const IDENT = /^-?[_a-zA-Z\u{b7}-\u{10ffff}][\w\u{b7}-\u{10ffff}-]*/u;

function parseCompound(s: string): [Compound, number] | null {
  const c: Compound = { classes: [], attrs: [], not: [] };
  let i = 0;
  const tag = s.match(/^(\*|[a-zA-Z][\w-]*)/);
  if (tag) { if (tag[1] !== '*') c.tag = tag[1].toLowerCase(); i = tag[0].length; }
  while (i < s.length) {
    const ch = s[i];
    if (ch === '.' || ch === '#') {
      const m = s.slice(i + 1).match(IDENT);
      if (!m) return null;
      if (ch === '.') c.classes.push(m[0]); else c.id = m[0];
      i += 1 + m[0].length;
    } else if (ch === '[') {
      const end = seek(s, i, ']');
      if (end < 0) return null;
      const m = s.slice(i + 1, end).trim().match(/^([\w:-]+)\s*(?:([*^$~|]?=)\s*("(?:[^"\\]|\\[^])*"|'(?:[^'\\]|\\[^])*'|[^\s\]]+))?$/);
      if (!m) return null;
      c.attrs.push({ name: m[1].toLowerCase(), op: m[2] as Compound['attrs'][number]['op'], value: m[2] ? unquote(m[3]) : undefined });
      i = end + 1;
    } else if (ch === ':') {
      if (s.startsWith(':first-child', i)) { c.firstChild = true; i += 12; continue; }
      if (s.startsWith(':last-child', i)) { c.lastChild = true; i += 11; continue; }
      const nth = /^:nth-child\(\s*(?:(odd|even)|([+-]?\d*)n(?:\s*([+-])\s*(\d+))?|([+-]?\d+))\s*\)/i.exec(s.slice(i));
      if (nth) {
        const [all, word, a, sign, b, one] = nth;
        c.nth = word ? [2, word.toLowerCase() === 'odd' ? 1 : 0] : one !== undefined ? [0, +one] : [a === '' || a === '+' ? 1 : a === '-' ? -1 : +a, b ? +`${sign}${b}` : 0];
        i += all.length;
        continue;
      }
      if (s.startsWith(':not(', i)) {
        const end = seek(s, i, ')');
        const inner = parseCompound(s.slice(i + 5, end).trim());
        if (!inner) return null;
        c.not.push(inner[0]);
        i = end + 1;
        continue;
      }
      return null; // other pseudo-classes and pseudo-elements are outside the profile
    } else break;
  }
  return i ? [c, i] : null;
}

const specOf = (c: Compound): number =>
  (c.id ? 10000 : 0) + (c.classes.length + c.attrs.length + (c.firstChild ? 1 : 0) + (c.lastChild ? 1 : 0) + (c.nth ? 1 : 0)) * 100 + (c.tag ? 1 : 0) + c.not.reduce((s, n) => s + specOf(n), 0);

export function parseSelector(s: string): Selector | null {
  // The one pseudo-element of the format: the marker of a list item (CSS Lists 3).
  const m = /::marker$/i.exec(s);
  if (m) {
    const of = parseSelector(m.index ? s.slice(0, m.index) : '*');
    return of && !of.marker && !/[\s>+~]$/.test(s.slice(0, m.index)) ? { ...of, specificity: of.specificity + 1, marker: true } : null;
  }
  const parts: Selector['parts'] = [];
  let i = 0;
  let combinator: Selector['parts'][number]['combinator'] = '';
  while (i < s.length) {
    const ws = s.slice(i).match(/^\s*([>+~])?\s*/)!;
    if (ws[0].length) {
      i += ws[0].length;
      if (parts.length) combinator = (ws[1] as '>' | '+' | '~') ?? ' ';
      continue;
    }
    const r = parseCompound(s.slice(i));
    if (!r) return null;
    parts.push({ compound: r[0], combinator });
    combinator = '';
    i += r[1];
  }
  if (!parts.length) return null;
  // Stored right to left: parts[0] is the subject, and each part's combinator joins it to
  // the part on its left (parts[k + 1]); the leftmost part has none.
  const rtl = parts.reverse();
  return { parts: rtl, specificity: rtl.reduce((sum, p) => sum + specOf(p.compound), 0) };
}

/** What selector matching needs to know about an element. */
export interface SelectorElement {
  tag: string;
  attrs: Record<string, string>;
  parent: SelectorElement | null;
  /** Previous element sibling. */
  prev: SelectorElement | null;
  children?: readonly unknown[];
}

/** Which child of its parent an element is, from 1. */
const places = new WeakMap<SelectorElement, number>();
function placeOf(el: SelectorElement): number {
  let n = 0, at: SelectorElement | null = el;
  for (; at; at = at.prev) { const k = places.get(at); n++; if (k !== undefined) { n += k - 1; break; } }
  places.set(el, n);
  return n;
}
const isLast = (el: SelectorElement) => { const all = el.parent?.children; if (all) for (let i = all.length - 1; i >= 0; i--) if (typeof all[i] !== 'string') return all[i] === el; return true; };

function matchCompound(c: Compound, el: SelectorElement): boolean {
  if (c.tag && c.tag !== el.tag) return false;
  if (c.id && el.attrs.id !== c.id) return false;
  if (c.classes.length) {
    const cls = (el.attrs.class ?? '').split(/\s+/);
    if (!c.classes.every((k) => cls.includes(k))) return false;
  }
  for (const a of c.attrs) {
    const v = el.attrs[a.name];
    if (v === undefined) return false;
    if (!a.op) continue;
    const w = a.value ?? '';
    if (a.op === '=' && v !== w) return false;
    if (a.op === '*=' && !v.includes(w)) return false;
    if (a.op === '^=' && !v.startsWith(w)) return false;
    if (a.op === '$=' && !v.endsWith(w)) return false;
    if (a.op === '~=' && !v.split(/\s+/).includes(w)) return false;
    if (a.op === '|=' && v !== w && !v.startsWith(w + '-')) return false;
  }
  if (c.firstChild && el.prev) return false;
  if (c.lastChild && !isLast(el)) return false;
  if (c.nth) { const [a, b] = c.nth, n = placeOf(el) - b; if (a ? n % a || n / a < 0 : n) return false; }
  if (c.not.some((n) => matchCompound(n, el))) return false;
  return true;
}

export function matches(sel: Selector, el: SelectorElement): boolean {
  return matchFrom(sel, 0, el);
}

function matchFrom(sel: Selector, k: number, el: SelectorElement): boolean {
  if (!matchCompound(sel.parts[k].compound, el)) return false;
  if (k + 1 >= sel.parts.length) return true;
  const comb = sel.parts[k].combinator || ' ';
  if (comb === '>') return !!el.parent && matchFrom(sel, k + 1, el.parent);
  if (comb === '+') return !!el.prev && matchFrom(sel, k + 1, el.prev);
  if (comb === '~') { for (let p = el.prev; p; p = p.prev) if (matchFrom(sel, k + 1, p)) return true; return false; }
  for (let p = el.parent; p; p = p.parent) if (matchFrom(sel, k + 1, p)) return true;
  return false;
}

export interface FontFaceRule {
  family: string;
  weight: number;
  style: 'normal' | 'italic';
  /** URLs from src, in order. */
  urls: string[];
  unicodeRange?: string;
  /** size-adjust: the size of its letters against the font size, 1 when it is not said. */
  sizeAdjust?: number;
}

/** `size-adjust: 90%` as a number; nothing when there is none, or it says what it would be without it. */
const sizeAdjustOf = (v: string | undefined) => { const n = /^\s*(\d*\.?\d+)%\s*$/.exec(v ?? ''); return n && +n[1] > 0 && +n[1] !== 100 ? { sizeAdjust: +(+n[1] / 100).toFixed(6) } : {}; };

/** The @font-face rules of a stylesheet (a document's, or a font package's). */
export function fontFacesOf(css: string): FontFaceRule[] {
  return parseStylesheet(css).fontFaces.map((f) => ({
    family: unquote((f['font-family'] ?? '').trim()),
    weight: f['font-weight'] === 'bold' ? 700 : parseInt(f['font-weight'] ?? '400', 10) || 400,
    style: /italic|oblique/.test(f['font-style'] ?? '') ? 'italic' : 'normal',
    urls: [...(f.src ?? '').matchAll(/url\((["']?)([^)"']+)\1\)/g)].map((m) => m[2]),
    unicodeRange: f['unicode-range'],
    ...sizeAdjustOf(f['size-adjust']),
  }));
}

/** The rules at the top level of a stylesheet, by their places in its text. At-rules too, whole. */
export function topRules(css: string): { prelude: string; body: string; start: number; open: number; close: number }[] {
  const out: ReturnType<typeof topRules> = [];
  const over = (i: number): number => {
    if (css.startsWith('/*', i)) { const e = css.indexOf('*/', i + 2); return e < 0 ? css.length : e + 2; }
    if (css[i] === '"' || css[i] === "'") return pastString(css, i);
    return i + 1;
  };
  for (let i = 0, start = 0; i < css.length;) {
    if (css[i] === ';') { start = ++i; continue; }
    if (css[i] !== '{') { i = over(i); continue; }
    const open = i++;
    for (let depth = 1; i < css.length && depth; i = css[i] === '{' || css[i] === '}' ? i + 1 : over(i)) { if (css[i] === '{') depth++; else if (css[i] === '}' && !--depth) break; }
    const raw = css.slice(start, open), prelude = uncommented(raw).replace(/<!--|-->/g, '').trim();
    out.push({ prelude, body: css.slice(open + 1, i), start: start + raw.length - raw.trimStart().length, open, close: i });
    start = ++i;
  }
  return out;
}
