// The page of a document: its size and margins, how they differ
// on the first page and on left and right pages, the margin boxes with their content
// (running heads, page numbers), and the counter styles they are written in. Read from
// the @page rules by CSS Paged Media 3 and GCPM 3, for the part the format allows.
import { onLine } from './letters';
import type { Declaration } from './css';
import { unquote } from './cssstring';
import type { Block, CellBorder, InlineStyle } from './model';
import { isBorderArt } from './borderart';
import { borderWidth, drawnStyle, PX_PER_MM, type Cascade, type Computed } from './style';

/** One piece of a margin box's content, or of a `string-set` value. */
export type ContentPart =
  | { text: string }
  /** The block's own text: `content()` in `string-set`. */
  | { content: true }
  | { counter: 'page' | 'pages'; style: CounterStyle }
  /** A counter of the document, as it is at the element: `counter()` in `string-set`, for a chapter's number before the page's. */
  | { count: string; style: CounterStyle }
  | { string: string; which: 'first' | 'start' | 'last' | 'first-except' }
  /** The first word of the text of the page after: `pagehtml-first-word(next-page)`, the catchword of a printed book. */
  | { word: 'next-page' }
  /** A running element (`position: running(name)`): alone in its box. */
  | { element: string };

/** `string-set: name value`: a named string the element sets where it starts. */
export interface StringSet { name: string; parts: ContentPart[] }

export type CounterStyle = 'decimal' | 'hebrew' | 'lower-roman' | 'upper-roman' | 'lower-alpha' | 'upper-alpha' | 'pagehtml-daf';
export const COUNTER_STYLES: ReadonlySet<string> = new Set<string>(['decimal', 'hebrew', 'lower-roman', 'upper-roman', 'lower-alpha', 'upper-alpha', 'lower-latin', 'upper-latin', 'pagehtml-daf']);

/** The margin boxes the format has: the three above the page area and the three below it. */
export const MARGIN_BOXES = ['top-left', 'top-center', 'top-right', 'bottom-left', 'bottom-center', 'bottom-right'] as const;
export type MarginBoxName = (typeof MARGIN_BOXES)[number];

export interface MarginBox {
  name: MarginBoxName;
  parts: ContentPart[];
  style: InlineStyle;
  /** Line height in px. */
  lineHeight: number;
  dir: 'rtl' | 'ltr';
  /** Where the text sits in the box: its own `text-align`, or the box's default by its name. */
  align: 'left' | 'center' | 'right';
  valign: 'top' | 'middle' | 'bottom';
  /** Its padding above and below, px. */
  pad?: { top: number; bottom: number };
}

type Margins = { top: number | null; right: number | null; bottom: number | null; left: number | null };

/** A kind of page: first or not, left or right. */
export interface PageKind { margin: Margins; boxes: MarginBox[]; /** The line around the page, which takes no room. */ border?: PageBorder; /** The color of the paper. */ background?: string;
  /** Where the text stands in the height of the page (`align-content`); missing: at its top. */ align?: 'center' | 'end' | 'justify'; /** It ends at one height with the page that is open beside it (`--pagehtml-facing-pages: balance`). */ facing?: true; lineNumbers?: LineNumbers;
  /** All of the text is written on its side (`writing-mode`): the page is laid out straight, as wide as the text is high, and turned by this. Its heads are not. */ turn?: 90 | 270;
  /** What `@footnote` says of the room above the notes and the line there; missing: as the format has it. */ notes?: NoteArea; /** The areas its notes stand in, when there is more than one (`--pagehtml-note-areas`). */ areas?: NoteAreas }
/**
 * Several areas of notes on a page (`--pagehtml-note-areas`): from the top down, each row the names of those that stand side by
 * side, the first where lines start. `footnote` is of the notes that name none, or one that is not here. `of`: how each looks.
 */
export type MarginSide = 'outer' | 'inner' | 'left' | 'right';
export interface NoteAreas { /** One or two that stand around the text: the first at the inner side of the leaf. They are the first of `rows` too: where they cannot, they stand there. `widths`: how wide beside the text, px; missing: a share of the page. */ around?: { names: string[]; widths: (number | undefined)[] }; /** Those beside the text, in the margin: each note at the height of the line that calls it. How wide they are, and how far from the text, px. */ margin?: Record<string, { side: MarginSide; width: number; gap: number }>; rows: string[][]; of: Record<string, NoteArea>; /** Between two that stand side by side, px. */ gap: number }
/** The area of the footnotes: the room between the text and the line, the line, and the room between it and the notes, px. `clip`: what of the line is seen (`border-top-clip`), from the left; null: all of it; missing: a third, where the lines of the notes start. */
export interface NoteArea { above: number; below: number; line: CellBorder; clip?: ClipPart[] | null; content?: NoteContent; /** The notes are in this many columns, this far apart, px. */ columns?: { count: number; gap: number }; /** Only the columns were said: the line is the format's own. */ plain?: true }
/** What stands on that line, which is cut around it: words, or a running element (a drawing). `gap`: how far from it the line ends on its left and right, px. */
export interface NoteContent { parts: ContentPart[]; style: InlineStyle; lineHeight: number; dir: 'rtl' | 'ltr'; align: 'left' | 'center' | 'right'; gap: { left: number; right: number } }
/** A part of a line: px, a share of its length (`share`), or of what is left (`fr`). The first is seen, the second is not, and so on. */
export interface ClipPart { px?: number; share?: number; fr?: number }
/** The lines of the text are numbered beside it: every which one is written, what the first is, where the count starts again, and how far from the text the number ends, px (missing: a quarter of an inch). */
export interface LineNumbers { every: number; from: number; restart: 'page' | 'section' | 'document'; gap?: number }

export interface PageSetup {
  /** Page size and margins in px, from @page (null where the document does not say). */
  width: number | null;
  height: number | null;
  /** The margins of `@page` itself, before :first, :left and :right. */
  margin: Margins;
  /** The page progression: the root element's direction. The first page is a right page in `ltr`, a left page in `rtl`. */
  direction: 'rtl' | 'ltr';
  kinds: PageKinds;
  /** The look of `body`, which the numbers of lines have. */
  body?: InlineStyle;
  /** The numbers of footnotes start again on each page (`@page { counter-reset: footnote }`). */
  noteRestart?: true;
  /** Hebrew numbers that read as an ill word have two of their letters the other way round (`:root { --pagehtml-hebrew-numbers: clean }`). */
  cleanNumbers?: true;
  /** How far past the page's edge its color and what stands there are printed, to be cut off (`@page { bleed }`), px. */
  bleed?: number;
  /** What running elements hold, by name: blocks out of the text. */
  running?: Record<string, Omit<Block, 'id' | 'version'>[]>;
  /** Named pages (`@page name`, and blocks with `page: name`): the kinds of each name. */
  named: Record<string, PageKinds>;
}

/** `blankLeft`, `blankRight`: of a page put in so that the next one is on its side, when a rule speaks of it (`:blank`). `openLeft`, `openRight`: of the page a named group starts with, when a rule speaks of it (`:nth(1 of name)`). */
export interface PageKinds { left: PageKind; right: PageKind; firstLeft: PageKind; firstRight: PageKind; openLeft?: PageKind; openRight?: PageKind; blankLeft?: PageKind; blankRight?: PageKind; /** The size of the pages of this name, where it is not the document's. */ size?: { width: number; height: number } }

/** One side of the line around a page: how far its outer edge is from the paper's, and the line; no line where only the distance is said. */
export interface PageSide { at: number; line?: CellBorder }
export type PageBorder = Partial<Record<'top' | 'right' | 'bottom' | 'left', PageSide>>;

/** `--pagehtml-page-border` and its sides: `<distance> <width> <style> <color>`, or `none`. Undefined: not in the format. */
export function parsePageSide(v: string): PageSide | null | undefined {
  if (/^none$/i.test(v.trim())) return null;
  const m = v.trim().match(/^(\S+)\s+(\S+)\s+(solid|double|dotted|dashed|none|squares|checks|diamonds|dots|stars|hearts|flowers|triangles|zigzag|waves|thick-thin|thin-thick)(?:\s+(\S.*))?$/i), at = m && parseLen(m[1]), width = m && parseLen(m[2]);
  if (!m || at === null || width === null || at < 0 || width < 0) return undefined;
  const style = m[3].toLowerCase();
  if (isBorderArt(style)) return { at, ...(width ? { line: { width, color: m[4] ?? '#000', art: style } } : {}) };
  const used = borderWidth({ width, style, color: '' });
  return { at, ...(used ? { line: { width: used, color: m[4] ?? '#000', ...(drawnStyle(style) ? { style: drawnStyle(style) } : {}) } } : {}) };
}
/** `--pagehtml-line-numbers`: `none`, or `<every> [from <first>] [page | section | document] [<distance>]`. Undefined: not in the format. */
export function parseLineNumbers(v: string): LineNumbers | null | undefined {
  if (/^none$/i.test(v.trim())) return null;
  const m = v.trim().match(/^([1-9]\d*)(?:\s+from\s+(\d+))?(?:\s+(page|section|document))?(?:\s+(\S+))?$/), gap = m?.[4] === undefined ? undefined : parseLen(m[4]);
  if (!m || gap === null || (gap !== undefined && gap < 0)) return undefined;
  return { every: +m[1], from: m[2] === undefined ? 1 : +m[2], restart: (m[3] ?? 'page') as 'page', ...(gap === undefined ? {} : { gap }) };
}
export const lineNumbersCss = (n: LineNumbers | null, length: (px: number) => string): string => (n ? `${n.every}${n.from === 1 ? '' : ` from ${n.from}`} ${n.restart}${n.gap === undefined ? '' : ` ${length(n.gap)}`}` : 'none');
const PAGE_ALIGN: Record<string, PageKind['align']> = { center: 'center', end: 'end', 'space-between': 'justify' };
const PAGE_TURN: Record<string, PageKind['turn']> = { 'vertical-rl': 90, 'sideways-rl': 90, 'sideways-lr': 270 };
const PAGE_BORDER = /^--pagehtml-page-border(?:-(top|right|bottom|left))?$/;
function pageBorder(decls: Declaration[], bump: (k: string) => void): PageBorder | undefined {
  const out: PageBorder = {};
  for (const d of decls) {
    const m = d.property.match(PAGE_BORDER);
    if (!m) continue;
    const s = parsePageSide(d.value);
    if (s === undefined) { bump(`${d.property}: ${d.value}`); continue; }
    for (const k of m[1] ? [m[1] as 'top'] : (['top', 'right', 'bottom', 'left'] as const)) if (s) out[k] = s; else delete out[k];
  }
  return Object.values(out).some((s) => s.line) ? out : undefined;
}

/** The margins and boxes of one page. `opens`: it is the first of the pages of its name, or one with nothing of the text on it. */
export function pageKind(setup: PageSetup, first: boolean, right: boolean, name?: string, opens: boolean | 'blank' = false): PageKind {
  const kinds = (name !== undefined && setup.named?.[name]) || setup.kinds;
  if (opens === 'blank') { if (kinds.blankRight) return right ? kinds.blankRight : kinds.blankLeft!; } else if (opens && !first && kinds.openRight) return right ? kinds.openRight : kinds.openLeft!;
  return first ? (right ? kinds.firstRight : kinds.firstLeft) : right ? kinds.right : kinds.left;
}

/** The size of the pages of a name. */
/** Of a file whose `@page` gives no size, px. */
const A4 = [(210 / 25.4) * 96, (297 / 25.4) * 96];
export function pageSize(setup: PageSetup, name?: string): { width: number; height: number } {
  return (name !== undefined && setup.named?.[name]?.size) || { width: setup.width ?? A4[0], height: setup.height ?? A4[1] };
}

export const PAGE_SIZES: Record<string, [number, number]> = { a3: [297, 420], a4: [210, 297], a5: [148, 210], a6: [105, 148], b5: [176, 250], letter: [215.9, 279.4] };

export function parseLen(v: string): number | null {
  const m = v.toLowerCase().match(/^(-?[\d.]+)(mm|cm|in|pt|px|pc|q)?$/);
  if (!m) return null;
  const n = +m[1];
  return m[2] === 'mm' ? n * PX_PER_MM : m[2] === 'cm' ? n * PX_PER_MM * 10 : m[2] === 'in' ? n * 96 : m[2] === 'pt' ? (n * 96) / 72 : m[2] === 'pc' ? n * 16 : m[2] === 'q' ? (n * PX_PER_MM) / 4 : n;
}

/** The name and pseudo-classes of an @page selector, or null for one outside the format (a list of selectors). */
export function pagePseudo(p: string): { name: string | null; first: boolean; opens: boolean; blank: boolean; side: 'left' | 'right' | null } | null {
  const named = p.trim().match(/^([A-Za-z_][\w-]*)?((?::[\w-]+(?:\([^()]*\))?\s*)*)$/);
  if (!named) return null;
  const name = named[1] ?? null;
  const tokens = named[2].trim() ? named[2].trim().split(/(?=:)/).map((t) => t.trim()) : [];
  let first = false, opens = false, blank = false, side: 'left' | 'right' | null = null;
  for (const t of tokens) {
    // The first page of a group of named pages (GCPM 3, §8.1), under the name itself.
    const of = t.match(/^:nth\(\s*1\s+of\s+([\w-]+)\s*\)$/)?.[1];
    if (of !== undefined) { if (of !== name) return null; opens = true; continue; }
    if (t === ':first') first = true;
    else if (t === ':blank') blank = true;
    else if (t === ':left' || t === ':right') side = t.slice(1) as 'left' | 'right';
    else return null;
  }
  return { name, first, opens, blank, side };
}

/** `border-top-clip` (CSS Borders 4, §5.2): null for `none`, undefined for what is not in the format. */
export function parseClip(v: string, em = 16): ClipPart[] | null | undefined {
  if (v === 'none') return null;
  const out: ClipPart[] = [];
  for (const t of v.trim().toLowerCase().split(/\s+/)) {
    const m = t.match(/^(\d*\.?\d+)(fr|%|em)$/), px = m ? null : parseLen(t);
    if (m) out.push(m[2] === 'fr' ? { fr: +m[1] } : m[2] === '%' ? { share: +m[1] / 100 } : { px: +m[1] * em });
    else if (px !== null && px >= 0 && (/[a-z]$/.test(t) || px === 0)) out.push({ px }); else return undefined;
  }
  return out;
}

/** What is seen of the line above the notes, on a page `width` wide: where each piece starts, from the left, and how long it is, px. */
export function noteLine(area: Pick<NoteArea, 'clip'>, width: number, rtl: boolean): { x: number; width: number }[] {
  if (area.clip === undefined) return [{ x: rtl ? width - width / 3 : 0, width: width / 3 }];
  if (!area.clip) return [{ x: 0, width }];
  const fixed = area.clip.map((p) => p.px ?? (p.share !== undefined ? p.share * width : 0)), left = Math.max(0, width - fixed.reduce((a, b) => a + b, 0)), fr = area.clip.reduce((a, p) => a + (p.fr ?? 0), 0);
  const out: { x: number; width: number }[] = [];
  let x = 0;
  area.clip.forEach((p, i) => { const w = Math.min(width - x, p.fr ? (left * p.fr) / Math.max(1, fr) : fixed[i]); if (i % 2 === 0 && w > 0.01) out.push({ x, width: w }); x += Math.max(0, w); });
  return out;
}

/** What the area is where the file says nothing of it. */
const NOTE_LOOK: Declaration[] = [['margin-top', '7.5pt'], ['border-top-width', '0.5pt'], ['border-top-style', 'solid'], ['border-top-color', '#000'], ['padding-top', '4pt']].map(([property, value]) => ({ property, value, important: false }));

/** The margins these declarations give. `em` and `rem` are of the root's letters, `em` px. One that is no length is left out, as in CSS, and told. */
function margins(decls: Declaration[], into: Margins, em: number, bump?: (k: string) => void) {
  const long = (v: string) => { const m = /^(-?\d*\.?\d+)r?em$/i.exec(v); return m ? +m[1] * em : parseLen(v); };
  for (const d of decls) {
    const side = d.property.match(/^margin-(top|right|bottom|left)$/);
    if (d.property !== 'margin' && !side) continue;
    const v = d.value.trim().split(/\s+/).map(long);
    if (v.some((x) => x === null) || v.length > (side ? 1 : 4)) { bump?.(`@page ${d.property}: ${d.value.trim()}`); continue; }
    const [t, r = t, b = t, l = r] = v;
    if (side) into[side[1] as 'top'] = t; else { into.top = t; into.right = r; into.bottom = b; into.left = l; }
  }
}

const PAGE_OWN = /^(size|bleed|margin(-(top|right|bottom|left))?|counter-reset|counter-increment)$/;

/**
 * The page setup from the document's @page rules. A rule applies to a page if all its
 * pseudo-classes do; `:first` outweighs `:left` and `:right`, which outweigh `@page`
 * alone, and source order decides between equals (CSS Paged Media 3, §3.2). The page
 * inherits from the root element, and a margin box from the page.
 */
/** A name of an area of notes. */
export const AREA_NAME = /^[a-z_\u{b7}-\u{10ffff}][a-z0-9_\u{b7}-\u{10ffff}-]*$/u;
/** `--pagehtml-note-areas`: rows with commas between them, and names with spaces. Null: `none`; undefined: not in the format. */
export function parseNoteAreas(v: string): NotePlan | null | undefined {
  if (/^none$/i.test(v.trim())) return null;
  const rows: string[][] = [], margin: NotePlan['margin'] = [];
  let around: string[] | undefined;
  for (const r of v.trim().toLowerCase().split(/\s*,\s*/)) {
    const m = /^margin\(\s*(\S+?)(?:\s+(outer|inner|left|right))?\s*\)$/.exec(r), a = /^around\(\s*([^()]+?)\s*\)$/.exec(r);
    if (a) { if (rows.length || margin.length) return undefined; rows.push((around = a[1].split(/\s+/))); } else if (m) margin.push({ name: m[1], side: (m[2] ?? 'outer') as MarginSide }); else rows.push(r.split(/\s+/));
  }
  const all = [...rows.flat(), ...margin.map((m) => m.name)];
  if (!all.every((n) => AREA_NAME.test(n) && n !== 'none') || new Set(all).size < all.length || rows.some((r) => r.length > 4) || margin.some((m) => m.name === 'footnote') || (around && (around.length > 2 || around.includes('footnote')))) return undefined;
  return { rows: all.includes('footnote') ? rows : [...rows, ['footnote']], margin, ...(around ? { around } : {}) };
}
/** The areas `--pagehtml-note-areas` names: the rows at the foot of the page, and those in the margin. */
export interface NotePlan { rows: string[][]; margin: { name: string; side: MarginSide }[]; /** Around the text: also the first of `rows`. */ around?: string[] }
/** How wide an area in the margin is, and how far from the text, where nobody said. */
const ASIDE = { width: (18 * 96) / 25.4, gap: (3 * 96) / 25.4 };

export function readPageSetup(cascade: Cascade, root: Computed, inline: (c: Computed) => InlineStyle, bump: (k: string) => void): PageSetup {
  const rules = cascade.pages.map((r) => ({ rule: r, sel: pagePseudo(r.pseudo) }));
  const setup: PageSetup = {
    width: null, height: null, margin: { top: null, right: null, bottom: null, left: null }, direction: root.direction,
    kinds: undefined as unknown as PageSetup['kinds'], named: {}, ...(cascade.theme.clean ? { cleanNumbers: true as const } : {}),
  };
  const sizes: Record<string, { width: number | null; height: number | null }> = {};
  for (const { rule, sel } of rules) {
    if (!sel) { bump(`@page ${rule.pseudo.trim()} (not in the format)`); continue; }
    for (const b of rule.boxes) if (!(b.name === 'footnote' || (b.name.startsWith('footnote ') && AREA_NAME.test(b.name.slice(9)))) && !(MARGIN_BOXES as readonly string[]).includes(b.name)) bump(`@page @${b.name} (not in the format)`);
    for (const d of rule.declarations) {
      if (d.property === 'size') {
        if (sel.first || sel.side || sel.opens || sel.blank) { bump(`size in @page ${rule.pseudo.trim()}`); continue; }
        const at = sel.name === null ? setup : (sizes[sel.name] ??= { width: null, height: null });
        const v = d.value.toLowerCase().split(/\s+/);
        if (PAGE_SIZES[v[0]]) { const [w, h] = PAGE_SIZES[v[0]]; const land = v[1] === 'landscape'; at.width = (land ? h : w) * PX_PER_MM; at.height = (land ? w : h) * PX_PER_MM; }
        else { const len = v.map((x) => parseLen(x)); const [w, h] = [len[0], len.length > 1 ? len[1] : len[0]]; if (w && h && w > 0 && h > 0) { at.width = w; at.height = h; } else if (d.value.trim().toLowerCase() !== 'auto') bump(`size: ${d.value}`); }
      }
      if (d.property === 'bleed') { const v = /^auto$/i.test(d.value.trim()) ? 0 : parseLen(d.value); if (rule.pseudo.trim()) bump(`bleed in @page ${rule.pseudo.trim()}`); else if (v === null || v < 0) bump(`bleed: ${d.value}`); else if (v) setup.bleed = v; else delete setup.bleed; }
      if (d.property === 'writing-mode' && /:/.test(rule.pseudo)) bump(`writing-mode in @page ${rule.pseudo.trim()}`);
      if (d.property === 'counter-reset' && !rule.pseudo.trim() && /^(footnote|none)(\s+0)?$/.test(d.value.trim())) { if (d.value.startsWith('footnote')) setup.noteRestart = true; else delete setup.noteRestart; } else if (/^counter-(reset|increment)$/.test(d.property)) bump(`${d.property} in @page`);
    }
    margins(rule.declarations, !sel.first && !sel.side && !sel.name && !sel.blank ? setup.margin : { top: null, right: null, bottom: null, left: null }, root.fontSize, bump);
  }
  // Specificity (CSS Paged Media 3, §3.3): a page name, then :first, then :left or :right.
  const kind = (first: boolean, right: boolean, name: string | null = null, opens = first, blank = false): PageKind => {
    const side = right ? 'right' : 'left';
    const applying = rules
      .filter(({ sel }) => sel && (!sel.first || first) && (!sel.opens || opens) && (!sel.blank || blank) && (!sel.side || sel.side === side) && (!sel.name || sel.name === name))
      .map(({ rule, sel }, order) => ({ rule, spec: (sel!.name ? 100 : 0) + (sel!.first || sel!.opens ? 10 : 0) + (sel!.blank ? 10 : 0) + (sel!.side ? 1 : 0), order }))
      .sort((a, b) => a.spec - b.spec || a.order - b.order);
    const margin: Margins = { top: null, right: null, bottom: null, left: null };
    for (const { rule } of applying) margins(rule.declarations, margin, root.fontSize);
    const pageDecls = applying.flatMap(({ rule }) => rule.declarations.filter((d) => !PAGE_OWN.test(d.property)));
    const context = cascade.computeDeclarations(pageDecls, root);
    const boxes: MarginBox[] = [];
    for (const name of MARGIN_BOXES) {
      const decls = applying.flatMap(({ rule }) => rule.boxes.filter((b) => b.name === name).flatMap((b) => b.declarations));
      if (!decls.length) continue;
      const c = cascade.computeDeclarations(decls, context);
      if (c.content === 'none' || c.content === 'normal') continue;
      const parts = parseContent(c.content, false, bump);
      if (!parts) continue;
      const own = c.textAlign === 'start' ? (c.direction === 'rtl' ? 'right' : 'left') : c.textAlign === 'end' ? (c.direction === 'rtl' ? 'left' : 'right') : c.textAlign === 'justify' ? (c.direction === 'rtl' ? 'right' : 'left') : c.textAlign;
      const align = c.textAlignOwn ? own : name.endsWith('left') ? 'left' : name.endsWith('right') ? 'right' : 'center';
      const valign = c.verticalAlignRaw === 'top' || c.verticalAlignRaw === 'bottom' ? c.verticalAlignRaw : 'middle';
      const style = inline(onLine({ ...c, stretch: 1 }));
      boxes.push({ name, parts, style, lineHeight: style.lineHeight, dir: c.direction, align, valign, ...(c.paddingTop > 0 || c.paddingBottom > 0 ? { pad: { top: Math.max(0, c.paddingTop), bottom: Math.max(0, c.paddingBottom) } } : {}) });
    }
    const border = pageBorder(pageDecls, bump), background = context.backgroundColor === 'transparent' ? undefined : context.backgroundColor;
    const last = (name: string) => pageDecls.filter((d) => d.property === name).pop()?.value.trim() ?? '', align = PAGE_ALIGN[last('align-content')];
    const facing = last('--pagehtml-facing-pages') === 'balance';
    if (!/^(|none|balance)$/.test(last('--pagehtml-facing-pages'))) bump(`--pagehtml-facing-pages: ${last('--pagehtml-facing-pages')}`);
    // Of all the pages of a name, as their size is.
    const turn = PAGE_TURN[applying.filter(({ rule }) => !/:/.test(rule.pseudo)).flatMap(({ rule }) => rule.declarations.filter((d) => d.property === 'writing-mode')).pop()?.value.trim().toLowerCase() ?? ''];
    const declared = (box: string) => applying.flatMap(({ rule }) => rule.boxes.filter((b) => b.name === box).flatMap((b) => b.declarations));
    /** An area of notes as these say, and as the format has it where they do not. */
    const areaOf = (area: Declaration[]): NoteArea => {
      const said = area.filter((d) => /^border(-top)?-clip$/.test(d.property)).pop(), c = cascade.computeDeclarations([...NOTE_LOOK, ...area.filter((d) => !/^border(-top)?-clip$/.test(d.property))], context), clip = said && parseClip(said.value, c.fontSize);
      if (said && clip === undefined) bump(`@footnote ${said.property}: ${said.value}`);
      const parts = c.content === 'none' || c.content === 'normal' ? null : parseContent(c.content, false, bump), still = parts?.every((p) => 'text' in p || 'element' in p);
      if (parts && !still) bump(`@footnote content: ${c.content}`);
      const wrote = (p: string) => area.some((d) => d.property === p), rtl = c.direction === 'rtl', half = c.fontSize / 2;
      const at = !c.textAlignOwn ? 'center' : c.textAlign === 'end' ? (rtl ? 'left' : 'right') : c.textAlign === 'start' || c.textAlign === 'justify' ? (rtl ? 'right' : 'left') : c.textAlign, look = parts && inline(onLine({ ...c, stretch: 1 }));
      const content: NoteContent | undefined = parts?.length && still ? { parts, style: look!, lineHeight: look!.lineHeight, dir: c.direction, align: at, gap: { left: wrote('padding-left') ? Math.max(0, c.paddingLeft) : half, right: wrote('padding-right') ? Math.max(0, c.paddingRight) : half } } : undefined;
      // As wide as it says: no browser has this line, so none rounds it.
      return { above: Math.max(0, c.marginTop), below: Math.max(0, c.paddingTop), line: { width: borderWidth(c.borderTop) ? c.borderTop.width : 0, color: /^currentcolor$/i.test(c.borderTop.color) ? c.color : c.borderTop.color, ...(drawnStyle(c.borderTop.style) ? { style: drawnStyle(c.borderTop.style) } : {}) }, ...(clip === undefined ? {} : { clip }), ...(content ? { content } : {}), ...((c.columnCount ?? 1) > 1 ? { columns: { count: Math.min(c.columnCount!, 20), gap: c.columnGap ?? c.fontSize } } : {}), ...(area.every((d) => /^column(s|-count|-gap)$/.test(d.property)) ? { plain: true as const } : {}) };
    }
    const every = declared('footnote'), notes = every.length ? areaOf(every) : undefined, plan = last('--pagehtml-note-areas') ? parseNoteAreas(last('--pagehtml-note-areas')) : null, rows = plan?.rows;
    if (plan === undefined) bump(`--pagehtml-note-areas: ${last('--pagehtml-note-areas')}`);
    // What is said of all of them is said of each.
    const areas: NoteAreas | undefined = rows ? { rows, of: Object.fromEntries([...rows.flat(), ...plan!.margin.map((m) => m.name)].map((n) => [n, areaOf([...every, ...(n === 'footnote' ? [] : declared(`footnote ${n}`))])])), gap: ((v) => (v !== null && v !== undefined && v >= 0 ? v : context.fontSize))(parseLen(every.filter((d) => d.property === 'column-gap').pop()?.value ?? '')) } : undefined;
    if (areas && plan!.around) {
      areas.around = { names: plan!.around, widths: plan!.around.map((n) => parseLen([...every, ...declared(`footnote ${n}`)].filter((d) => d.property === 'width').pop()?.value ?? '') ?? undefined) };
      for (const n of plan!.around) delete areas.of[n].columns;
    }
    if (areas && plan!.margin.length) areas.margin = Object.fromEntries(plan!.margin.map(({ name, side }) => {
      const own = [...every, ...declared(`footnote ${name}`)], long = (p: string) => { const v = own.filter((d) => d.property === p).pop()?.value; return v === undefined ? null : parseLen(v); };
      return [name, { side, width: Math.max(1, long('width') ?? ASIDE.width), gap: Math.max(0, long('column-gap') ?? ASIDE.gap) }];
    }));
    const numbers = last('--pagehtml-line-numbers') ? parseLineNumbers(last('--pagehtml-line-numbers')) : null;
    if (numbers === undefined) bump(`--pagehtml-line-numbers: ${last('--pagehtml-line-numbers')}`);
    return { margin, boxes, ...(notes ? { notes } : {}), ...(areas ? { areas } : {}), ...(align ? { align } : {}), ...(facing ? { facing } : {}), ...(turn ? { turn } : {}), ...(numbers ? { lineNumbers: numbers } : {}), ...(border ? { border } : {}), ...(background ? { background } : {}) };
  };
  const kinds = (name: string | null): PageKinds => ({ left: kind(false, false, name), right: kind(false, true, name), firstLeft: kind(true, false, name), firstRight: kind(true, true, name),
    ...(name !== null && rules.some(({ sel }) => sel?.name === name && sel.opens) ? { openLeft: kind(false, false, name, true), openRight: kind(false, true, name, true) } : {}),
    ...(rules.some(({ sel }) => sel?.blank && (!sel.name || sel.name === name)) ? { blankLeft: kind(false, false, name, false, true), blankRight: kind(false, true, name, false, true) } : {}) });
  setup.kinds = kinds(null);
  let narrow = false;
  for (const { sel } of rules) if (sel?.name && !setup.named[sel.name]) setup.named[sel.name] = kinds(sel.name);
  for (const [name, s] of Object.entries(sizes)) if (s.width !== null && s.height !== null && (Math.abs(s.width - (setup.width ?? 0)) > 0.05 || Math.abs(s.height - (setup.height ?? 0)) > 0.05)) setup.named[name].size = { width: s.width, height: s.height };
  // The pages of one name have one column width (the format, "עמודים").
  for (const { size: _s, ...k } of [setup.kinds, ...Object.values(setup.named)]) {
    const widths = Object.values(k as Record<string, PageKind>).map((x) => (x.turn ? (x.margin.top ?? 0) + (x.margin.bottom ?? 0) : (x.margin.left ?? 0) + (x.margin.right ?? 0)));
    // So have their notes.
    if (new Set(Object.values(k as Record<string, PageKind>).map((x) => JSON.stringify(x.areas ? [x.areas.rows, x.areas.gap, x.areas.margin, x.areas.around, Object.values(x.areas.of).map((a) => a.columns)] : x.notes?.columns))).size > 1) bump('pages of one name with other columns of notes (one is used)');
    for (const x of Object.entries(k as Record<string, PageKind>)) for (const m of Object.values(x[1].areas?.margin ?? {})) {
      const right = /right/i.test(x[0]), side = m.side === 'left' || (m.side === 'outer') !== right ? (m.side === 'right' ? 'right' : 'left') : 'right';
      if (m.gap + m.width > (x[1].margin[side] ?? 0) + 0.05) narrow = true;
    }
    if (Math.max(...widths) - Math.min(...widths) > 0.05) { bump('pages of one name with different widths (one is used)'); break; }
  }
  if (narrow) bump('notes in a margin narrower than they are');
  return setup;
}

/**
 * `content` of a margin box (strings, counter(page), counter(pages), string()), or a
 * `string-set` value (strings, content() and counters of the document). Null, with a report, for anything else.
 */
export function parseContent(v: string, forStringSet: boolean, bump: (k: string) => void): ContentPart[] | null {
  const parts: ContentPart[] = [];
  const re = /\s*("(?:[^"\\]|\\[^])*"|'(?:[^'\\]|\\[^])*'|[\w-]+\([^)]*\)|\S+)/g;
  for (const m of v.matchAll(re)) {
    const t = m[1];
    if (t[0] === '"' || t[0] === "'") { parts.push({ text: unquote(t) }); continue; }
    const f = t.match(/^([\w-]+)\(\s*([^)]*?)\s*\)$/);
    const args = f ? f[2].split(',').map((a) => a.trim()).filter(Boolean) : [];
    if (forStringSet && f && f[1] === 'content' && (args.length === 0 || (args.length === 1 && args[0] === 'text'))) { parts.push({ content: true }); continue; }
    if (!forStringSet && f && f[1] === 'counter' && (args[0] === 'page' || args[0] === 'pages') && args.length <= 2 && (!args[1] || COUNTER_STYLES.has(args[1]))) {
      const style = (args[1] ?? 'decimal').replace('latin', 'alpha') as CounterStyle;
      parts.push({ counter: args[0], style });
      continue;
    }
    if (forStringSet && f && f[1] === 'counter' && NAME.test(args[0] ?? '') && args[0] !== 'page' && args[0] !== 'pages' && args.length <= 2 && (!args[1] || COUNTER_STYLES.has(args[1]))) {
      parts.push({ count: args[0], style: (args[1] ?? 'decimal').replace('latin', 'alpha') as CounterStyle });
      continue;
    }
    if (!forStringSet && f && f[1] === 'string' && args.length >= 1 && args.length <= 2 && (!args[1] || ['first', 'start', 'last', 'first-except'].includes(args[1]))) {
      parts.push({ string: args[0], which: (args[1] ?? 'first') as 'first' });
      continue;
    }
    if (!forStringSet && f && f[1] === 'pagehtml-first-word' && args.length === 1 && args[0] === 'next-page') { parts.push({ word: 'next-page' }); continue; }
    if (!forStringSet && f && f[1] === 'element' && args.length === 1 && v.trim() === t) return [{ element: args[0] }];
    bump(`${forStringSet ? 'string-set' : 'content'}: ${f ? f[1] + '()' : t} (not in the format)`);
    return null;
  }
  return parts;
}

const NAME = /^-?[_a-z\u{b7}-\u{10ffff}][\w\u{b7}-\u{10ffff}-]*$/iu;
/** What stands before a page's number: counters of the document at its target, and words between them. */
export type Prefix = ({ text: string } | { count: string; style: CounterStyle })[];

/**
 * `content` of an inline element: `target-counter(attr(href url), page)`, with a counter
 * style or without, and before it other counters of the same target and strings (a chapter's
 * number: "2-14"). Null for any other value (`normal` included).
 */
export function parseTargetCounter(v: string): { style: CounterStyle; prefix?: Prefix } | null {
  const prefix: Prefix = [], re = /\s*(?:("(?:[^"\\]|\\[^])*"|'(?:[^'\\]|\\[^])*')|target-counter\(\s*attr\(\s*href(?:\s+url)?\s*\)\s*,\s*([^\s,()]+)\s*(?:,\s*([\w-]+)\s*)?\))\s*/y;
  for (let i = 0; i < v.length; i = re.lastIndex) {
    const m = re.exec(v);
    if (!m || (m[3] && !COUNTER_STYLES.has(m[3]))) return null;
    if (m[1]) { prefix.push({ text: unquote(m[1]) }); continue; }
    const style = (m[3] ?? 'decimal').replace('latin', 'alpha') as CounterStyle;
    // The page's number ends it.
    if (m[2] === 'page') return re.lastIndex === v.length ? { style, ...(prefix.length ? { prefix } : {}) } : null;
    if (m[2] === 'pages' || !NAME.test(m[2])) return null;
    prefix.push({ count: m[2], style });
  }
  return null;
}

/** A field: what `content` of an inline element says, with where its link goes; null for any other value. */
export function parseField(v: string, href: string | undefined): { target: string; style: CounterStyle; what?: 'text' | 'here' | 'all'; prefix?: Prefix } | { target: string; style: CounterStyle; what: 'string'; which: 'first' | 'start' | 'last' | 'first-except' } | { target: string; style: CounterStyle; what: 'count' } | null {
  const to = href?.startsWith('#') && href.length > 1 ? href.slice(1) : undefined;
  const page = parseTargetCounter(v);
  if (page) return to === undefined ? null : { target: to, ...page };
  if (/^target-text\(\s*attr\(\s*href(?:\s+url)?\s*\)\s*(?:,\s*content\s*)?\)$/.test(v.trim())) return to === undefined ? null : { target: to, style: 'decimal', what: 'text' };
  const s = v.trim().match(/^string\(\s*([\w-]+)\s*(?:,\s*(first|start|last|first-except)\s*)?\)$/);
  if (s) return { target: s[1], style: 'decimal', what: 'string', which: (s[2] ?? 'first') as 'first' };
  const m = v.trim().match(/^counter\(\s*(-?[_a-z\u{b7}-\u{10ffff}][\w\u{b7}-\u{10ffff}-]*)\s*(?:,\s*([\w-]+)\s*)?\)$/iu);
  if (!m || (m[2] && !COUNTER_STYLES.has(m[2]))) return null;
  if (m[1] !== 'page' && m[1] !== 'pages') return { target: m[1], style: (m[2] ?? 'decimal').replace('latin', 'alpha') as CounterStyle, what: 'count' };
  return { target: '', style: (m[2] ?? 'decimal').replace('latin', 'alpha') as CounterStyle, what: m[1] === 'page' ? 'here' : 'all' };
}

/** `string-set`: `none`, or pairs of a name and its value, separated by commas. */
export function parseStringSet(v: string, bump: (k: string) => void): StringSet[] {
  if (v === 'none') return [];
  const out: StringSet[] = [];
  for (const pair of v.match(/(?:"(?:[^"\\]|\\[^])*"|'(?:[^'\\]|\\[^])*'|\([^)]*\)|[^,])+/g) ?? []) {
    const m = pair.trim().match(/^([\w-]+)\s+([\s\S]+)$/);
    if (!m) { bump('string-set without a value'); continue; }
    const parts = parseContent(m[2], true, bump);
    if (parts) out.push({ name: m[1], parts });
  }
  return out;
}

const ADDITIVE: Record<string, [number, string][]> = {
  // CSS Counter Styles 3, §6.1: hebrew, 1 to 10999.
  hebrew: [[10000, 'י׳'], [9000, 'ט׳'], [8000, 'ח׳'], [7000, 'ז׳'], [6000, 'ו׳'], [5000, 'ה׳'], [4000, 'ד׳'], [3000, 'ג׳'], [2000, 'ב׳'], [1000, 'א׳'],
    [400, 'ת'], [300, 'ש'], [200, 'ר'], [100, 'ק'], [90, 'צ'], [80, 'פ'], [70, 'ע'], [60, 'ס'], [50, 'נ'], [40, 'מ'], [30, 'ל'], [20, 'כ'],
    [19, 'יט'], [18, 'יח'], [17, 'יז'], [16, 'טז'], [15, 'טו'], [10, 'י'], [9, 'ט'], [8, 'ח'], [7, 'ז'], [6, 'ו'], [5, 'ה'], [4, 'ד'], [3, 'ג'], [2, 'ב'], [1, 'א']],
  'lower-roman': [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']],
};
const RANGE: Record<string, number> = { hebrew: 10999, 'pagehtml-daf': 21998, 'lower-roman': 3999, 'upper-roman': 3999 };

/** Numbers that read as an ill word, and what is written for each where the document asks (`--pagehtml-hebrew-numbers: clean`): the last three digits, after any thousands. */
const CLEAN: Record<number, string> = { 270: 'ער', 272: 'ערב', 275: 'ערה', 298: 'רחצ', 304: 'דש', 344: 'שדמ', 698: 'תרחצ', 744: 'תשדמ' };

/** A counter's value in a counter style, as CSS Counter Styles 3 writes it; decimal outside the style's range. `clean`: as `--pagehtml-hebrew-numbers: clean` asks (cleanNumbers). */
export function formatCounter(n: number, style: CounterStyle, clean = false): string {
  if (style === 'decimal' || n < 1 || (RANGE[style] !== undefined && n > RANGE[style])) return String(n);
  // A leaf and its side: 1 is א ע״א, 2 is א ע״ב, 3 is ב ע״א. The space does not break, so a side stays with its leaf.
  if (style === 'pagehtml-daf') return `${formatCounter(Math.ceil(n / 2), 'hebrew', clean)}\u00a0ע״${n % 2 ? 'א' : 'ב'}`;
  if (style === 'lower-alpha' || style === 'upper-alpha') {
    let s = '';
    for (let k = n; k > 0; k = Math.floor((k - 1) / 26)) s = String.fromCharCode(97 + ((k - 1) % 26)) + s;
    return style === 'upper-alpha' ? s.toUpperCase() : s;
  }
  if (clean && style === 'hebrew' && CLEAN[n % 1000]) return (n < 1000 ? '' : formatCounter(n - (n % 1000), 'hebrew')) + CLEAN[n % 1000];
  const table = ADDITIVE[style === 'upper-roman' ? 'lower-roman' : style];
  let s = '';
  let k = n;
  for (const [v, sym] of table) while (k >= v) { s += sym; k -= v; }
  return style === 'upper-roman' ? s.toUpperCase() : s;
}
