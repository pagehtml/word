// Formatting a paragraph, as an editor asks for it: each function gives what the
// blocks become, for a `setBlockStyle` change (change.ts). What a style already gives is not
// written again, so a paragraph brought back to its style is tied to it as before.
import { LETTER_PROPS } from './letters';
import { isOwn } from './fields';
import { isReview } from './review';
import { languageOf } from './content';
import { parseStylesheet } from './css';
import { splitCss } from './cssstring';
import { Dresser, withStyle } from './dress';
import type { HtmlNode } from './html';
import { withWrap, type Block, type CellPos, type Doc, type InlineStyle, type ListMark, type MarkerPart, type Wrap } from './model';
import type { PageSetup, Prefix } from './page';
import { contentCss } from './pages';
import { frameOf, stylesheetOf } from './reform';
import { elementOf, listAround, mainTree, seatOf } from './serialize';
import { expand, type Computed, type Element } from './style';
import { addStyle, changeStyle, namedChapter, namedString, cssOfLook, dropStyle, stylesOfSheet, type DocStyle, type ParagraphStyle, type StyleEdit, type StyleKey } from './styles';

export interface BlockEdit { block: number; element?: Wrap; list?: ListMark | null; unlist?: true; /** The cell it is in now, of a table that is written from its elements (table.ts). */ cell?: CellPos }

type Node = HtmlNode & { parentNode?: Node | null };

/** The element a block has, or gets when its text has none of its own. */
const own = (b: Block): Wrap => elementOf(b) ?? { tag: 'div', attrs: [] };

/** What an element comes to at a block's place. */
function computedAs(doc: Doc, b: Block, w: Wrap): Computed | undefined {
  const look = mainTree(doc)?.look;
  if (!look) return undefined;
  const n = look.element(b.source?.node);
  const parent = (b.source?.kind === 'element' && !/^(td|th|aside|body|caption)$/.test(n?.tag ?? '') ? n?.parent : n) as Element | null | undefined;
  return new Dresser(look).block(w, seatOf(look, b, parent ?? null), null, false).c;
}
/** What a block's own element says of it: its margins without those of what is around it. */
/** What it would look like with this element as its own. */
export const lookAs = (doc: Doc, b: Block, el: Wrap): Computed | undefined => computedAs(doc, b, el);
export const blockLook = (doc: Doc, b: Block): Computed | undefined => computedAs(doc, b, own(b));

/** The computed block properties, as text to compare: the page name and raw values say nothing of the look. */
const same = (a: Computed | undefined, b: Computed | undefined) => JSON.stringify({ ...a, textAlignOwn: 0 }) === JSON.stringify({ ...b, textAlignOwn: 0 });

/** The attributes without some properties of `style`. */
function without(attrs: Wrap['attrs'], properties: string[]): Wrap['attrs'] {
  if (!attrs.some((a) => a.name === 'style')) return attrs;
  const left = withStyle(attrs, properties.map((p) => `${p}: `));
  return left.flatMap((a) => {
    if (a.name !== 'style') return [a];
    const value = splitCss(a.value, ';').map((d) => d.trim()).filter((d) => d.trim() && !properties.some((p) => d.trim() === `${p}:`)).join('; ');
    return value ? [{ ...a, value }] : [];
  });
}

/** A block with these declarations, longhands and logical properties as the format has them. */
export function withCss(doc: Doc, id: number, css: Record<string, string>): BlockEdit {
  const b = doc.get(id);
  let w = own(b);
  for (const [property, value] of Object.entries(css)) {
    // What `style` says of the same thing by another name goes: a shorthand, a side by its direction.
    const old = parsed(w).filter((d) => d.property !== property && overlaps(d.property, property, b.dir));
    let attrs = w.attrs;
    for (const d of old) {
      const parts = expand(d, b.dir), mine = new Set(expand({ property, value, important: false }, b.dir).map((x) => x.property));
      attrs = withStyle(without(attrs, [d.property]), parts.filter((x) => !mine.has(x.property)).map((x) => `${x.property}: ${x.value}`));
    }
    const bare = { ...w, attrs: without(attrs, [property]) }, dressed = { ...w, attrs: withStyle(attrs, [`${property}: ${value}`]) };
    w = same(computedAs(doc, b, bare), computedAs(doc, b, dressed)) ? bare : dressed;
  }
  return { block: id, element: w };
}
/** What a block says of itself in `style`: the names of the properties. */
export const ownCss = (b: Block): string[] => [...new Set(parsed(own(b)).map((d) => d.property))];
/** A block without these: it is as its style says. */
export const withoutCss = (b: Block, properties: string[]): BlockEdit => { const w = own(b); return { block: b.id, element: { ...w, attrs: without(w.attrs, properties) } }; };
const parsed = (w: Wrap) => parseStylesheet(`x{${w.attrs.find((a) => a.name === 'style')?.value ?? ''}}`).rules[0]?.declarations ?? [];
const overlaps = (a: string, b: string, dir: 'rtl' | 'ltr') => {
  const names = (p: string) => expand({ property: p, value: '0', important: false }, dir).map((x) => x.property);
  const x = names(a);
  return names(b).some((p) => x.includes(p));
};

/** A block in the other direction, or this one. An alignment to a side by its name stays at the start or the end. */
export function withDirection(doc: Doc, id: number, dir: 'rtl' | 'ltr'): BlockEdit {
  const b = doc.get(id);
  const w = own(b);
  const bare = without(w.attrs, ['direction']).filter((a) => a.name !== 'dir');
  const align = b.format?.align;
  const turned = { ...w, attrs: [...bare, { name: 'dir', value: dir }] };
  const c = computedAs(doc, b, turned);
  const edit: BlockEdit = { block: id, element: c && c.direction !== dir ? { ...turned, attrs: withStyle(turned.attrs, [`direction: ${dir}`]) } : turned };
  if (c && (c.textAlign === 'left' || c.textAlign === 'right') && (align === 'start' || align === 'end')) edit.element!.attrs = withStyle(edit.element!.attrs, [`text-align: ${align}`]);
  if (b.list) edit.list = { ...b.list, dir };
  return edit;
}

// Lists.

/** The list a paragraph is an item of. */
export function listOf(doc: Doc, b: Block): ListMark | null {
  if (!b.format?.marker) return null;
  if (b.list) return b.list;
  const look = mainTree(doc)?.look;
  return (look && b.source && listAround(look, b.source.node)) || null;
}

/** A paragraph that counters number: what takes its number off. */
function uncounted(b: Block): string[] | null {
  if (b.list || !b.format?.counters?.parts || !elementOf(b)) return null;
  return ['display: block', 'counter-increment: none', 'counter-set: none', ...(b.format.indent < 0 ? ['text-indent: 0'] : [])];
}
/** It has a sign: an item of a list, or numbered by counters. */
export const marked = (doc: Doc, b: Block): boolean => !!b.format?.marker && (!!uncounted(b) || listOf(doc, b) !== null);
/** The paragraph an element becomes out of its list: the number it had there stays behind. */
const asParagraph = (w: Wrap): Wrap => ({ ...w, tag: w.tag === 'li' ? 'p' : w.tag, attrs: w.attrs.filter((a) => w.tag !== 'li' || a.name !== 'value') });
const bare = (b: Block, w: Wrap): Wrap => { const off = uncounted(b); return off ? { ...w, attrs: withStyle(without(w.attrs, off.map((d) => d.split(':')[0])), off) } : w; };

/** Take paragraphs out of their lists: no sign, and the room of the list goes with it. */
export function outOfList(doc: Doc, ids: number[]): BlockEdit[] {
  return ids.filter((id) => marked(doc, doc.get(id))).map((id) => {
    const b = doc.get(id), w = elementOf(b);
    // A list item that is the paragraph itself is a paragraph with its attributes.
    const element = !w ? fromItem(b) : w.tag === 'li' || uncounted(b) ? bare(b, asParagraph(w)) : undefined;
    return { block: id, ...(listOf(doc, b) ? { list: null } : {}), ...(element ? { element } : {}) };
  });
}
/** The element of text that stands straight in an li, beside a list in it. */
function fromItem(b: Block): Wrap {
  const n = b.source?.node as Node | undefined;
  return n?.tagName === 'li' && !b.list ? { tag: 'p', attrs: (n.attrs ?? []).filter((a) => a.name !== 'id' && a.name !== 'value') } : { tag: 'div', attrs: [] };
}

/** Make paragraphs items of a list. One after an item of the same kind goes on in its list, and stands where it does. */
export function intoList(doc: Doc, ids: number[], tag: 'ol' | 'ul', type: string): BlockEdit[] {
  let before: ListMark | null = null, li: Wrap['attrs'] | undefined;
  const first = doc.indexOf(ids[0]), prev = first > 0 ? doc.blocks[first - 1] : undefined, here = doc.blocks[first];
  if (prev && prev.note === here.note && prev.cell === here.cell && prev.multicol === here.multicol) {
    before = listOf(doc, prev);
    if (before && (before.tag !== tag || before.type !== type || before.dir !== prev.dir)) before = null;
    li = before?.li ?? (before && elementOf(prev)?.tag === 'li' ? elementOf(prev)!.attrs : undefined);
  }
  return ids.flatMap((id): BlockEdit[] => {
    const b = doc.get(id), was = listOf(doc, b), w = elementOf(b);
    if (was && was.tag === tag && was.type === type) return [];
    return [{ block: id, list: { tag, type, dir: b.dir, ...(before?.dir === b.dir && li?.length ? { li: spacing(li) } : {}) }, ...(w && (w.tag === 'li' || uncounted(b)) ? { element: bare(b, asParagraph(w)) } : {}) }];
  });
}
/** Of an item's attributes, its place: its class says how its own text looks, and a border is its own. */
const spacing = (attrs: Wrap['attrs']) => attrs.flatMap((a) => {
  if (a.name !== 'style') return [];
  const css = parsed({ tag: 'li', attrs: [a] }).filter((d) => /^margin-(left|right|inline|inline-start|inline-end)$/.test(d.property));
  return css.length ? [{ name: 'style', value: css.map((d) => `${d.property}: ${d.value}`).join('; ') }] : [];
});

/** An item with a number of its own, from which the ones after it go on; null: the next in its list. */
export function withNumber(doc: Doc, id: number, n: number | null): BlockEdit | undefined {
  const b = doc.get(id), w = elementOf(b);
  if (listOf(doc, b)?.tag !== 'ol') return undefined;
  const put = (attrs: Wrap['attrs']) => [...attrs.filter((a) => a.name !== 'value'), ...(n === null ? [] : [{ name: 'value', value: String(n) }])];
  if (w?.tag === 'li' && !b.list) return { block: id, element: { ...w, attrs: put(w.attrs) } };
  return { block: id, list: { ...listOf(doc, b)!, li: put(b.list?.li ?? []) } };
}

/** The item a paragraph made by Enter in an item is: where an `li` of its own does not simply follow. */
export function nextItem(doc: Doc, b: Block): ListMark | undefined {
  const n = b.source?.node as Node | undefined;
  if (b.list !== undefined || !b.format?.marker || !n || (b.source!.kind === 'element' && n.tagName === 'li')) return undefined;
  const mark = listOf(doc, b);
  let li: Node | null | undefined = n;
  while (li && li.tagName !== 'li') li = li.parentNode;
  return mark && li ? { ...mark, li: (li.attrs ?? []).filter((a) => a.name !== 'id' && a.name !== 'value') } : undefined;
}

// Styles.

/** The classes in use in a document, each with the heading it is on, or nothing. */
function tagsOf(doc: Doc): Map<string, string> {
  const tags = new Map<string, string>();
  for (const b of doc.blocks) {
    const w = elementOf(b);
    if (w) for (const c of classes(w)) if (!tags.get(c)) tags.set(c, /^h[1-6]$/.test(w.tag) ? w.tag : '');
    for (const r of b.runs ?? []) for (const x of r.style.wrap ?? []) for (const c of classes(x)) if (!tags.has(c)) tags.set(c, '');
  }
  return tags;
}
const known = new WeakMap<Doc, { css: string; styles: DocStyle[] }>();
/** The styles of a document, in the order of its stylesheet: the named ones, or the elements it gives a look. */
export function docStyles(doc: Doc): DocStyle[] {
  const css = stylesheetOf(doc), text = css.join('\0'), has = known.get(doc);
  if (has?.css === text) return has.styles;
  const styles = stylesOfSheet(css, tagsOf(doc), languageOf(doc));
  known.set(doc, { css: text, styles });
  return styles;
}
export const paragraphStyles = (doc: Doc): DocStyle[] => docStyles(doc).filter((s) => s.kind === 'paragraph');
const classes = (w: Wrap) => (w.attrs.find((a) => a.name === 'class')?.value ?? '').split(/\s+/).filter(Boolean);

/** The stylesheet with a style changed (styles.ts); what is based on it follows. */
export const editedStyle = (doc: Doc, key: StyleKey, edit: StyleEdit): string[] => changeStyle(stylesheetOf(doc), key, edit, tagsOf(doc), languageOf(doc));
export const addedStyle = (doc: Doc, name: string, like?: StyleKey, css?: Record<string, string>) => addStyle(stylesheetOf(doc), name, like, css, tagsOf(doc), languageOf(doc));
/** The page the stylesheet gives, as it is now. */
export const pageOf = (doc: Doc): PageSetup | undefined => mainTree(doc)?.page;
/** The style's text under a name, for running heads. */
export const withString = (doc: Doc, key: StyleKey) => namedString(stylesheetOf(doc), key, tagsOf(doc));
/** The number of a paragraph without the words around it, as a string says it: a chapter's. Undefined: it has none, or one of a plain list. */
export function numberOf(b: Block | undefined): Prefix | undefined {
  const all = b?.format?.counters?.parts ?? [], is = (p: MarkerPart) => 'counter' in p, from = all.findIndex(is);
  if (from < 0 || all.some((p) => 'counter' in p && p.counter === 'list-item')) return undefined;
  return all.slice(from, all.length - [...all].reverse().findIndex(is)).map((p) => ('text' in p ? p : { count: p.counter, style: p.style }));
}
export const withChapter = (doc: Doc, key: StyleKey, parts: Prefix) => namedChapter(stylesheetOf(doc), key, contentCss(parts), tagsOf(doc));
/** The stylesheet without a style, and its paragraphs in the one that takes its place, with what they have of their own. */
export function droppedStyle(doc: Doc, key: StyleKey): { css: string[]; to: DocStyle | undefined; blocks: BlockEdit[] } | null {
  const r = dropStyle(stylesheetOf(doc), key, tagsOf(doc), languageOf(doc));
  if (!r) return null;
  const blocks: BlockEdit[] = [];
  for (const b of doc.blocks) {
    const w = elementOf(b), { to } = r;
    if (to && w && classes(w).includes(key.className!)) blocks.push(movedStyle(b, key, to));
  }
  return { ...r, blocks };
}
/** A paragraph of one style in another, with what it has of its own. */
export function movedStyle(b: Block, from: StyleKey, to: StyleKey): BlockEdit {
  const w = own(b), rest = classes(w).filter((c) => c !== from.className), list = [...(to.className ? [to.className] : []), ...rest].join(' ');
  return { block: b.id, element: { tag: /^(p|h[1-6])$/.test(w.tag) ? to.tag : w.tag, attrs: [...(list ? [{ name: 'class', value: list }] : []), ...w.attrs.filter((a) => a.name !== 'class')] } };
}
/** The level a paragraph is a heading of; 0: an ordinary one. Undefined: it is neither, as an item of a list. */
export function levelOf(b: Block): number | undefined { const m = /^(?:p|h([1-6]))$/.exec(elementOf(b)?.tag ?? ''); return m ? +(m[1] ?? 0) : undefined; }

/** The paragraphs of a style as headings of this level, or as ordinary ones (0), and the stylesheet with which they look as they did. Null: its level is its
    element's own, or no paragraph is of it. */
export function leveledStyle(doc: Doc, s: ParagraphStyle, level: number): { css: string[]; blocks: BlockEdit[] } | null {
  if (s.className === undefined) return null;
  const tag = level ? `h${level}` : 'p', its = doc.blocks.filter((b) => { const w = elementOf(b); return !!w && /^(p|h[1-6])$/.test(w.tag) && classes(w).includes(s.className!); });
  if (!its.length) return null;
  const was = lookOfStyle(doc, its[0], s), now = lookOfStyle(doc, its[0], { ...s, tag });
  const css = Object.fromEntries(Object.entries(was).filter(([p, v]) => now[p] !== v));
  return { css: Object.keys(css).length ? editedStyle(doc, s, { css, alone: true }) : stylesheetOf(doc), blocks: its.map((b) => ({ block: b.id, element: { ...elementOf(b)!, tag } })) };
}

/** What a style comes to for a paragraph with nothing of its own, where this one stands: what the style does not say too. */
export function lookOfStyle(doc: Doc, b: Block, s: ParagraphStyle): Record<string, string> {
  const c = computedAs(doc, b, withParagraphStyle(b, s).element!);
  return c ? cssOfLook(c) : {};
}

/** What a style would have to say for a bare paragraph of it to look as this one does, with its text as `text`. */
export function styleFrom(doc: Doc, b: Block, s: ParagraphStyle, text: InlineStyle | undefined): Record<string, string> {
  const of = (c: Computed | undefined, t?: InlineStyle): Record<string, string> => {
    if (!c) return {};
    // A raised word says nothing of the paragraph's size.
    const own = t && t.verticalAlign === 'baseline' ? { fontFamily: t.fontFamily, fontSize: t.fontSize, fontWeight: t.fontWeight, fontStyle: t.fontStyle, letterSpacing: t.letterSpacing ?? 0, caps: t.caps, stretch: t.stretch ?? 1, color: t.color, textDecoration: t.textDecoration } : {};
    return cssOfLook({ ...c, ...own });
  };
  const bare = of(computedAs(doc, b, withParagraphStyle(b, s).element!)), now = of(blockLook(doc, b), text);
  return Object.fromEntries(Object.entries(now).filter(([p, v]) => bare[p] !== v));
}

/** The style a block is of. */
export function styleOf<S extends ParagraphStyle>(b: Block, styles: S[]): S | undefined {
  const w = elementOf(b), has = w ? classes(w) : [];
  return styles.find((s) => s.className !== undefined && has.includes(s.className)) ?? styles.find((s) => s.className === undefined && s.tag === (w && /^h[1-6]$/.test(w.tag) ? w.tag : 'p'));
}

/** A block in a style: its element, with nothing of its own but the direction and the language. A paragraph in a list stays an item. */
export function withParagraphStyle(b: Block, s: ParagraphStyle): BlockEdit {
  const keep = own(b).attrs.filter((a) => a.name === 'dir' || a.name === 'lang');
  const item = elementOf(b)?.tag === 'li' && b.list === undefined;
  return { block: b.id, element: { tag: item ? 'li' : s.tag, attrs: [...(s.className ? [{ name: 'class', value: s.className }] : []), ...keep] } };
}

// Text.

const LINK = (w: Wrap) => w.tag === 'a';

/**
 * Text raised, lowered, or on the line again, in the size `sup` and `sub` have in this
 * document's stylesheet.
 */
export function raised(doc: Doc, b: Block, s: InlineStyle, to: InlineStyle['verticalAlign']): InlineStyle {
  if (s.verticalAlign === to) return s;
  const size = (at: 'super' | 'sub') => {
    const frame = frameOf(doc, b), look = mainTree(doc)?.look;
    if (!frame || !look) return 1 / 1.2;
    const c = look.cascade.compute(new Dresser(look).element({ tag: at === 'super' ? 'sup' : 'sub', attrs: [] }, frame.el, null), frame.c);
    return c.fontSize / frame.c.fontSize || 1;
  };
  let fontSize = s.fontSize, lineHeight = s.lineHeight;
  const flat = b.format?.base;
  if (s.verticalAlign !== 'baseline') {
    const k = size(s.verticalAlign);
    fontSize /= k;
    // A raised run may take no room in its line (line-height: 0): on the line it takes the block's.
    lineHeight = lineHeight ? lineHeight / k : flat ? (flat.lineHeight / flat.fontSize) * fontSize : fontSize * 1.2;
  }
  if (to !== 'baseline') { const k = size(to); fontSize *= k; lineHeight *= k; }
  // The paragraph's own size exactly, not a hair off it.
  if (flat && Math.abs(fontSize - flat.fontSize) < 0.01) { fontSize = flat.fontSize; lineHeight = flat.lineHeight; }
  return doc.restyle(withWrap({ ...s }, s.wrap?.filter((w) => w.tag !== 'sup' && w.tag !== 'sub')), { verticalAlign: to, fontSize, lineHeight });
}

/** Text as its paragraph's style has it, with nothing of its own. A link stays one, and so does a field, a box to check and a date. */
export function cleared(doc: Doc, b: Block, s: InlineStyle): InlineStyle {
  const base = b.format?.base;
  return base ? doc.style(withWrap({ ...base }, s.wrap?.filter((w) => isOwn(w) || isReview(w) || w.hidden))) : s;
}

/** The number of a note's call, as text that calls nothing. */
export function uncalled(doc: Doc, s: InlineStyle): InlineStyle {
  return doc.style(withWrap({ ...s }, s.wrap?.filter((w) => !LINK(w) || !w.attrs.some((a) => a.name === 'role' && a.value === 'doc-noteref'))));
}

/**
 * Text of a paragraph of one style that goes on in a paragraph of another: it takes the look
 * of that one, and keeps what it had of its own.
 */
export function rebased(doc: Doc, s: InlineStyle, from: InlineStyle, to: InlineStyle): InlineStyle {
  if (from.key === to.key) return s;
  const { key: _k, ...made } = { ...s };
  for (const k of ['fontFamily', 'fontWeight', 'fontStyle', 'fontKerning', 'letterSpacing', 'lang', 'textDecoration', 'color', 'backgroundColor', ...LETTER_PROPS] as const) {
    if (String(s[k]) === String(from[k])) Object.assign(made, { [k]: to[k] });
  }
  // `b` in a bold paragraph is bolder than it, and in another it is bold.
  const [heavy, bold] = [from.fontWeight >= 600, to.fontWeight >= 600];
  if (heavy !== bold && s.fontWeight === (heavy ? 900 : 700) && s.wrap?.some((w) => /^(b|strong)$/.test(w.tag))) made.fontWeight = bold ? 900 : 700;
  // A raised letter is a part of the size around it.
  if (s.fontSize === from.fontSize || s.verticalAlign !== 'baseline') made.fontSize = +(s.fontSize * (to.fontSize / from.fontSize)).toFixed(4);
  if (s.fontSize === from.fontSize && s.lineHeight === from.lineHeight) { made.fontSize = to.fontSize; made.lineHeight = to.lineHeight; } else made.lineHeight = made.fontSize * (to.lineHeight / to.fontSize) * ((s.lineHeight / s.fontSize) / (from.lineHeight / from.fontSize));
  if (made.fontKerning === undefined) delete made.fontKerning;
  return doc.restyle(withWrap({ ...s }, s.wrap), made);
}
