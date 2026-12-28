// The styles of a document, and changes of them. A style is a rule of the
// stylesheet with a name, and says all of itself: between rules there is no inheritance
//. So a change of one goes on, here, to the styles based on it, in all they have
// as it had. Each function gives the stylesheet's new text; what a change does not touch in
// it stays as it was written.
import { LETTER_CSS, letterLook, LETTER_PROPS, linesCss, linesOf, oneKind } from './letters';
import { isReview } from './review';
import { contentWords, headingLevel } from './content';
import { parseDeclarations, parseSelector, topRules } from './css';
import { uncommented, unquote } from './cssstring';
import { Dresser } from './dress';
import { withWrap, styleKey, type Block, type Doc, type InlineStyle } from './model';
import { parseStringSet, type Prefix } from './page';
import { contentCss } from './pages';
import { asWritten } from './theme';
import { frameOf } from './reform';
import { mainTree } from './serialize';
import { lineHeightPx, PX_PER_MM, PX_PER_PT, type Computed } from './style';

/** Which style: its class, or an element the stylesheet gives a look. */
export interface StyleKey { tag: string; className?: string }

/** A style of the document, as one picks it from a list. */
export interface ParagraphStyle extends StyleKey {
  /** The name whoever writes sees. */
  name: string;
  parent?: string;
}

export interface DocStyle extends ParagraphStyle {
  /** A style of paragraphs, or of a stretch of text in them. */
  kind: 'paragraph' | 'text';
  /** What its rule says, in longhands. */
  css: Record<string, string>;
}

/** What to change in a style. `css`: longhands, with logical names for the sides of a line; null takes one out. */
export interface StyleEdit { name?: string; parent?: string | null; css?: Record<string, string | null>; /** What is based on it stays as it is. */ alone?: true }

interface Span { sheet: number; start: number; open: number; close: number }
interface Found extends DocStyle { rules: Span[]; named: boolean }

const quoted = (t: string) => { const s = t.replace(/[\\<>{};\n\r]/g, ''); return s.includes('"') ? `'${s.replace(/'/g, '׳')}'` : `"${s}"`; };

/** A box's shorthand, apart. The rest as it is. */
function apart(property: string, value: string): [string, string][] {
  const v = value.split(/\s+(?![^(]*\))/);
  const box = /^(margin|padding)(?:-(block|inline))?$/.exec(property);
  if (box?.[2]) return [[`${property}-start`, v[0]], [`${property}-end`, v[1] ?? v[0]]].map(([p, x]) => [NAMES[p] ?? p, x]);
  if (box) return [[`${property}-top`, v[0]], [`${property}-right`, v[1] ?? v[0]], [`${property}-bottom`, v[2] ?? v[0]], [`${property}-left`, v[3] ?? v[1] ?? v[0]]];
  return [[NAMES[property] ?? property, value]];
}
const NAMES: Record<string, string> = {
  'margin-block-start': 'margin-top', 'margin-block-end': 'margin-bottom', 'padding-block-start': 'padding-top', 'padding-block-end': 'padding-bottom',
  'page-break-before': 'break-before', 'page-break-after': 'break-after', 'page-break-inside': 'break-inside', 'text-decoration-line': 'text-decoration', background: 'background-color',
};

const PARAGRAPH = /^(text-align|text-indent|orphans|widows|line-height|margin-top|margin-bottom|break-(before|after|inside))$/;

/** What a style of an element is called when the stylesheet gives it no name: by the language of the document. */
const nameOfTag = (tag: string, lang?: string) => (tag === 'p' ? contentWords(lang).normal : contentWords(lang).heading(tag[1]));

/** The styles of a stylesheet, in its order. `tags`: the element each class is on, in the document. `lang`: of the document. */
function find(sheets: string[], tags: Map<string, string>, lang?: string): Found[] {
  const out: Found[] = [];
  sheets.forEach((text, sheet) => {
    for (const r of topRules(text)) {
      const s = r.prelude.startsWith('@') ? null : parseSelector(r.prelude), c = s?.parts.length === 1 ? s.parts[0].compound : undefined;
      // The look of its numbers is not of the style's text.
      if (!c || s!.marker || c.id || c.attrs.length || c.not.length || c.firstChild || c.lastChild || c.nth || c.classes.length > 1 || (!c.classes.length && !/^(p|h[1-6])$/.test(c.tag ?? ''))) continue;
      const className = c.classes[0], decls = parseDeclarations(uncommented(text.slice(r.open + 1, r.close)));
      const get = (p: string) => { const v = decls.find((d) => d.property === p)?.value; return v === undefined ? undefined : unquote(v); };
      let f = out.find((x) => x.className === className && (className !== undefined || x.tag === c.tag));
      if (!f) {
        // A table's style has a list of its own (tablestyles.ts).
        if (className !== undefined && (get('--pagehtml-style-name') === undefined || get('--pagehtml-style-for') === 'table')) continue;
        f = { name: '', tag: c.tag ?? '', ...(className === undefined ? {} : { className }), kind: 'paragraph', css: {}, rules: [], named: false };
        out.push(f);
      }
      if (get('--pagehtml-style-name') !== undefined) { f.name = get('--pagehtml-style-name')!; f.named = true; }
      if (get('--pagehtml-style-parent')) f.parent = get('--pagehtml-style-parent');
      for (const d of decls) if (!d.property.startsWith('--pagehtml-style-')) for (const [p, v] of apart(d.property, d.value)) f.css[p] = v;
      f.rules.push({ sheet, start: r.start, open: r.open, close: r.close });
    }
  });
  for (const f of out) {
    if (f.className === undefined) f.name ||= nameOfTag(f.tag, lang);
    // A style of characters says nothing of a paragraph.
    else if (!Object.keys(f.css).some((p) => PARAGRAPH.test(p))) { f.kind = 'text'; f.tag = 'span'; }
  }
  const tagOf = (f: Found, seen: Found[] = []): string => {
    const level = headingLevel(f.name), up = f.parent === undefined ? undefined : out.find((x) => x.name === f.parent && x.kind === 'paragraph');
    return tags.get(f.className!) || f.tag || (level && level < 7 ? `h${level}` : up && up !== f && !seen.includes(up) ? tagOf(up, [...seen, f]) : 'p');
  };
  for (const f of out) if (f.className !== undefined && f.kind === 'paragraph') f.tag = tagOf(f);
  // With named styles, an element with no name is only what the others are written over.
  return out.some((f) => f.named) ? out.filter((f) => f.named) : out;
}

const NONE = new Map<string, string>();
/** The styles of a stylesheet: the named ones, or, in a file with none, the elements it gives a look. */
export function stylesOfSheet(css: string[], tags = NONE, lang?: string): DocStyle[] {
  const all = find(css, tags, lang);
  if (!all.some((f) => f.named) && !all.some((f) => f.tag === 'p')) all.unshift({ name: nameOfTag('p', lang), tag: 'p', kind: 'paragraph', css: {}, rules: [], named: false });
  return all.map(({ rules: _r, named: _n, ...s }) => s);
}

const is = (k: StyleKey) => (s: StyleKey) => (k.className === undefined ? s.className === undefined && s.tag === k.tag : s.className === k.className);

/** A value to compare: lengths in px, words in small letters. */
function norm(p: string, v: string | undefined): string | undefined {
  if (v === undefined) return undefined;
  const t = v.trim().replace(/\s+/g, ' ').replace(/(-?[\d.]+)(px|pt|mm|cm|in)\b/gi, (_, n, u: string) => `${+(+n * ({ px: 1, pt: PX_PER_PT, mm: PX_PER_MM, cm: PX_PER_MM * 10, in: 96 } as Record<string, number>)[u.toLowerCase()]).toFixed(2)}px`).replace(/\b0px\b/g, '0');
  if (p === 'font-weight') return t.replace(/^bold$/i, '700').replace(/^normal$/i, '400');
  if (p === 'letter-spacing') return t.replace(/^normal$/i, '0');
  return p === 'font-family' ? t.replace(/["']/g, '').replace(/\s*,\s*/g, ',') : t.toLowerCase();
}

type Sets = Map<Found, Record<string, string | null>>;

/** The text of the stylesheet with these changes in the rules of its styles. */
function written(sheets: string[], sets: Sets): string[] {
  for (const [f, set] of sets) sets.set(f, Object.fromEntries(Object.entries(set).map(([p, v]) => [p, v && asWritten(v)])));
  const out = [...sheets], edits: { at: Span; text: string }[] = [], more: string[] = [];
  for (const [f, set] of sets) {
    const gone = new Set(Object.keys(set)), last = f.rules[f.rules.length - 1];
    const add = Object.entries(set).filter(([, v]) => v !== null).map(([property, value]) => ({ property, value: value!, important: false }));
    const body = (d: { property: string; value: string; important: boolean }[]) => ` ${d.map((x) => `${x.property}: ${x.value}${x.important ? ' !important' : ''};`).join(' ')} `;
    // A rule after the last one of a style that names the same element with others would have the last word.
    const after = last && f.className === undefined && topRules(sheets[last.sheet]).some((r) => r.start > last.close && r.prelude.split(',').some((s) => s.trim().toLowerCase() === f.tag));
    if (!last || after) more.push(`${f.className === undefined ? f.tag : `.${f.className}`} {${body(add)}}`);
    for (const at of f.rules) {
      const was = parseDeclarations(uncommented(sheets[at.sheet].slice(at.open + 1, at.close)));
      const left = was.flatMap((d) => { const parts = apart(d.property, d.value); return parts.some(([p]) => gone.has(p)) ? parts.filter(([p]) => !gone.has(p)).map(([property, value]) => ({ property, value, important: d.important })) : [d]; });
      // In the place it had, for whoever reads the file; new ones at the end.
      const mine = at === last && !after ? add : [];
      const put = was.filter((d) => mine.some((a) => a.property === d.property)).map((d) => d.property);
      const all = put.length === mine.length && left.length === was.length - put.length ? was.map((d) => mine.find((a) => a.property === d.property) ?? d) : [...left, ...mine];
      edits.push({ at, text: body(all) });
    }
  }
  for (const { at, text } of edits.sort((a, b) => b.at.open - a.at.open)) out[at.sheet] = out[at.sheet].slice(0, at.open + 1) + text + out[at.sheet].slice(at.close);
  if (more.length) { if (!out.length) out.push(''); out[out.length - 1] = `${out[out.length - 1].trimEnd()}\n${more.join('\n')}\n`; }
  return out;
}

/** Styles based on this one, at any distance. */
function under(all: Found[], f: Found, seen = new Set<Found>([f])): Set<Found> {
  for (const s of all) if (s.parent === f.name && s.kind === f.kind && !seen.has(s)) { seen.add(s); under(all, s, seen); }
  return seen;
}

/** One style and what it had: those based on it take what changed, where they had the same. */
function flow(all: Found[], f: Found, change: Record<string, string | null>, sets: Sets, seen = new Set<Found>()) {
  if (seen.has(f)) return;
  seen.add(f);
  const was = f.css;
  const real = Object.fromEntries(Object.entries(change).filter(([p, v]) => norm(p, was[p]) !== norm(p, v ?? undefined)));
  if (!Object.keys(real).length) return;
  sets.set(f, { ...sets.get(f), ...real });
  for (const s of all) if (s !== f && s.parent === f.name && s.kind === f.kind) flow(all, s, Object.fromEntries(Object.entries(real).filter(([p]) => norm(p, s.css[p]) === norm(p, was[p]))), sets, seen);
}

/** The font Word had for a style says nothing of another one that was chosen. */
const font = (css: Record<string, string | null>) => ('font-family' in css && !('--pagehtml-source-font' in css) ? { ...css, '--pagehtml-source-font': null } : css);

/** A style changed: its name, what it is based on, what it says. What is based on it follows. */
export function changeStyle(css: string[], key: StyleKey, edit: StyleEdit, tags = NONE, lang?: string): string[] {
  let all = find(css, tags, lang);
  let f = all.find(is(key));
  if (!f) { f = { name: nameOfTag(key.tag, lang), tag: key.tag, kind: 'paragraph', css: {}, rules: [], named: false }; all = [...all, f]; }
  const sets: Sets = new Map(), change: Record<string, string | null> = {};
  const say = (s: Found, p: string, v: string | null) => sets.set(s, { ...sets.get(s), [p]: v });
  if (edit.parent !== undefined && edit.parent !== (f.parent ?? null)) {
    const up = edit.parent === null ? undefined : all.find((s) => s.name === edit.parent && s.kind === f.kind);
    // Never on itself, by whatever way round.
    if (edit.parent === null || (up && !under(all, f).has(up))) {
      const old = all.find((s) => s.name === f.parent && s.kind === f.kind);
      if (old && up) for (const p of new Set([...Object.keys(old.css), ...Object.keys(up.css)])) if (norm(p, f.css[p]) === norm(p, old.css[p])) change[p] = up.css[p] ?? null;
      say(f, '--pagehtml-style-parent', up ? quoted(up.name) : null);
    }
  }
  if (edit.css) Object.assign(change, font(edit.css));
  if (edit.alone) for (const [p, v] of Object.entries(change)) say(f, p, v); else flow(all, f, change, sets);
  const name = edit.name === undefined ? undefined : unquote(quoted(edit.name.trim()));
  if (name && name !== f.name && !all.some((s) => s.name === name)) {
    say(f, '--pagehtml-style-name', quoted(name));
    for (const s of all) if (s.parent === f.name) say(s, '--pagehtml-style-parent', quoted(name));
  }
  return sets.size ? written(css, sets) : css;
}

/**
 * A new style. `like`: the one it is based on; it says all that one says, and `css` over it.
 * In a file whose styles are elements with no name, they get their names now, so that they
 * and the new one are of one list. Its name has to be free (else null).
 */
export function addStyle(css: string[], name: string, like: StyleKey | undefined, set: Record<string, string> = {}, tags = NONE, lang?: string): { css: string[]; style: DocStyle } | null {
  name = unquote(quoted(name.trim()));
  let all = find(css, tags, lang);
  if (!name || all.some((s) => s.name === name)) return null;
  if (!all.some((s) => s.named)) {
    const names: Sets = new Map(all.map((s) => [s, { '--pagehtml-style-name': quoted(s.name) }]));
    if (!all.some((s) => s.tag === 'p')) names.set({ name: nameOfTag('p', lang), tag: 'p', kind: 'paragraph', css: {}, rules: [], named: false }, { '--pagehtml-style-name': quoted(nameOfTag('p', lang)) });
    css = written(css, names);
    all = find(css, tags);
  }
  const taken = new Set([...tags.keys(), ...css.flatMap((t) => [...t.matchAll(/\.(-?[_a-zA-Z\u{b7}-\u{10ffff}][\w\u{b7}-\u{10ffff}-]*)/gu)].map((m) => m[1]))]);
  let base = name.toLowerCase().replace(/[^\p{L}\p{M}\p{N}]+/gu, '-').replace(/^-+|-+$/g, '') || 'style';
  if (!/^[_a-z\u{b7}-\u{10ffff}]/u.test(base)) base = `s-${base}`;
  let className = base;
  for (let n = 2; taken.has(className); n++) className = `${base}-${n}`;
  const up = like && all.find(is(like));
  const says: Record<string, string> = { ...up?.css };
  for (const [p, v] of Object.entries(font(set))) if (v === null) delete says[p]; else says[p] = v;
  // What makes it a style of paragraphs, and not of characters.
  if (up?.kind !== 'text' && !Object.keys(says).some((p) => PARAGRAPH.test(p))) Object.assign(says, { orphans: '2', widows: '2' });
  const rule = `.${className} { ${Object.entries({ '--pagehtml-style-name': quoted(name), ...(up ? { '--pagehtml-style-parent': quoted(up.name) } : {}), ...says }).map(([p, v]) => `${p}: ${asWritten(v)};`).join(' ')} }`;
  // After the last style, before the classes of direct formatting, which go over the styles.
  const last = all.flatMap((s) => s.rules).sort((a, b) => a.sheet - b.sheet || a.close - b.close).pop(), out = [...css];
  if (last) out[last.sheet] = `${out[last.sheet].slice(0, last.close + 1)}\n${rule}${out[last.sheet].slice(last.close + 1)}`;
  else out.push(`\n${rule}\n`);
  return { css: out, style: stylesOfSheet(out, tags).find((s) => s.className === className)! };
}

/** The names a style gives its text to, for running heads (`string-set: name content()`). */
export const stringsOfStyle = (s: DocStyle): string[] => parseStringSet(s.css['string-set'] ?? 'none', () => {}).filter((x) => x.parts.length === 1 && 'content' in x.parts[0]).map((x) => x.name);

/** A style whose text a running head can say. That style alone: what is based on it has text of its own. */
export const namedString = (css: string[], key: StyleKey, tags = NONE) => withNamed(css, key, tags, (s) => stringsOfStyle(s)[0], 'content()');
/** The strings a style sets of the numbers of its headings, and what stands after each number: for the number of the page. */
export const chaptersOfStyle = (s: DocStyle): { name: string; parts: Prefix; after: string }[] => parseStringSet(s.css['string-set'] ?? 'none', () => {}).flatMap(({ name, parts }) => {
  if (!parts.some((p) => 'count' in p) || !parts.every((p) => 'count' in p || 'text' in p)) return [];
  const last = parts[parts.length - 1];
  return [{ name, parts: parts as Prefix, after: 'text' in last ? last.text : '' }];
});
/** The same, for the number of a chapter: `value` is what `string-set` says. */
export const namedChapter = (css: string[], key: StyleKey, value: string, tags = NONE) => withNamed(css, key, tags, (s) => chaptersOfStyle(s).find((c) => contentCss(c.parts) === value)?.name, value, 'number-of-');
function withNamed(css: string[], key: StyleKey, tags: typeof NONE, had: (s: DocStyle) => string | undefined, value: string, pre = ''): { css: string[]; name: string } {
  const all = find(css, tags);
  const f: Found = all.find(is(key)) ?? { name: '', tag: key.tag, kind: 'paragraph', css: {}, rules: [], named: false };
  const has = had(f);
  if (has) return { css, name: has };
  const taken = new Set(css.flatMap((t) => [...t.matchAll(/\bstring-set\s*:((?:"(?:[^"\\]|\\[^])*"|'(?:[^'\\]|\\[^])*'|[^;}"'])*)/g)].flatMap((m) => parseStringSet(m[1].trim(), () => {}).map((x) => x.name))));
  const base = pre + (/^h[1-6]$/.test(f.tag) ? `heading-${f.tag[1]}` : 'running');
  let name = base;
  for (let n = 2; taken.has(name); n++) name = `${base}-${n}`;
  const was = f.css['string-set'];
  return { css: written(css, new Map([[f, { 'string-set': `${was && was !== 'none' ? `${was}, ` : ''}${name} ${value}` }]])), name };
}

/** A style taken out. `to`: the one its paragraphs go to: what it was based on, or the ordinary one. An element's style stays. */
export function dropStyle(css: string[], key: StyleKey, tags = NONE, lang?: string): { css: string[]; to: DocStyle | undefined } | null {
  const all = find(css, tags, lang), f = all.find(is(key));
  if (!f || f.className === undefined) return null;
  const to = all.find((s) => s !== f && s.name === f.parent && s.kind === f.kind) ?? (f.kind === 'text' ? undefined : all.find((s) => s !== f && s.kind === 'paragraph' && (/^(normal|רגיל)$/i.test(s.name) || s.tag === 'p')) ?? all.find((s) => s !== f && s.kind === 'paragraph'));
  if (f.kind === 'paragraph' && !to) return null;
  const sets: Sets = new Map();
  // Never on itself: what stood above goes on standing above.
  for (const s of all) if (s !== f && s.parent === f.name) sets.set(s, { '--pagehtml-style-parent': to && to !== s && to.name === f.parent ? quoted(to.name) : null });
  const out = written(css, sets);
  for (const at of find(out, tags).find(is(key))!.rules.reverse()) out[at.sheet] = out[at.sheet].slice(0, at.start).trimEnd() + out[at.sheet].slice(at.close + 1);
  return { css: out, to: to && stylesOfSheet(out, tags, lang).find(is(to)) };
}

const pt = (px: number) => (px ? `${+(px / PX_PER_PT).toFixed(3)}pt` : '0');
const GENERIC = new Set(['serif', 'sans-serif', 'monospace', 'cursive', 'fantasy', 'system-ui']);
export const familyCss = (f: string[]) => f.map((x) => (GENERIC.has(x) ? x : `"${x.replace(/["\\]/g, '')}"`)).join(', ');

/** What a paragraph comes to, as a style would say it. */
export function cssOfLook(c: Computed): Record<string, string> {
  const rtl = c.direction === 'rtl', side = (l: number, r: number, start: boolean) => pt(start === rtl ? r : l);
  const border = (b: Computed['borderTop']) => (b.style === 'none' || b.style === 'hidden' ? 'none' : `${pt(b.width)} ${b.style} ${b.color}`);
  return {
    color: c.color, 'font-family': familyCss(c.fontFamily), 'font-size': pt(c.fontSize), 'font-weight': String(c.fontWeight), 'font-style': c.fontStyle, 'letter-spacing': pt(c.letterSpacing), ...Object.fromEntries([...(oneKind(c.textDecoration) ? linesCss(linesOf(c.textDecoration)) : linesCss(linesOf(c.textDecoration).slice(0, 1))), ...LETTER_CSS.caps(c), ...LETTER_CSS.stretch(c)].map((d) => [d.slice(0, d.indexOf(':')), d.slice(d.indexOf(':') + 2)])),
    'line-height': 'factor' in c.lineHeight ? String(+c.lineHeight.factor.toFixed(4)) : pt(c.lineHeight.px), '--pagehtml-line-height-min': c.lineMin ? pt(c.lineMin) : 'none', '--pagehtml-line-height-fit': !c.lineFit ? 'none' : 'factor' in c.lineFit ? String(+c.lineFit.factor.toFixed(4)) : pt(c.lineFit.px), 'text-align': c.textAlign, 'text-align-last': c.alignLast, 'text-indent': pt(c.textIndent),
    'margin-top': pt(c.marginTop), 'margin-bottom': pt(c.marginBottom), 'margin-inline-start': side(c.marginLeft, c.marginRight, true), 'margin-inline-end': side(c.marginLeft, c.marginRight, false),
    orphans: String(c.orphans), widows: String(c.widows), 'break-before': c.breakBefore, 'break-after': c.breakAfter, 'break-inside': c.breakInside, 'background-color': c.backgroundColor,
    'padding-top': pt(c.paddingTop), 'padding-bottom': pt(c.paddingBottom), 'padding-left': pt(c.paddingLeft), 'padding-right': pt(c.paddingRight),
    'border-top': border(c.borderTop), 'border-bottom': border(c.borderBottom), 'border-left': border(c.borderLeft), 'border-right': border(c.borderRight),
  };
}

/** Text in a style of characters, with nothing else of its own but a link; none: as its paragraph has it. */
export function inTextStyle(doc: Doc, b: Block, s: InlineStyle, className: string | undefined): InlineStyle {
  const frame = frameOf(doc, b), look = mainTree(doc)?.look, base = b.format?.base;
  if (!frame || !look || !base) return s;
  const wrap = [...(s.wrap ?? []).filter((w) => w.tag === 'a' || isReview(w)), ...(className === undefined ? [] : [{ tag: 'span', attrs: [{ name: 'class', value: className }] }])];
  const c = new Dresser(look).plain(frame, [frame], wrap).pop()?.c ?? frame.c;
  const made: InlineStyle = {
    ...base, ...(base.fontKerning ? { fontKerning: c.fontKerning } : {}), fontFamily: c.fontFamily, fontSize: c.fontSize, fontWeight: c.fontWeight, fontStyle: c.fontStyle, verticalAlign: c.verticalAlign, lineHeight: lineHeightPx(c), lang: c.lang, textDecoration: c.textDecoration, color: c.color, backgroundColor: c.backgroundColor,
    ...(c.letterSpacing ? { letterSpacing: c.letterSpacing } : {}),
  };
  for (const k of LETTER_PROPS) delete made[k];
  Object.assign(made, letterLook(c));
  if (!c.letterSpacing) delete made.letterSpacing;
  made.key = styleKey(made);
  return doc.style(withWrap(made, wrap));
}
