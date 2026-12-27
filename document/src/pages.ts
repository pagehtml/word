// The page of a whole document, and changes of it: its size and margins, and what
// stands in them on right, left and first pages. The rules of @page are changed in the
// stylesheet's text, as styles are (styles.ts), and only those a change speaks of. A change
// is of all pages: what a named page (a section) said of the same thing goes. A change of a
// section is of the pages of its name alone.
import { parseDeclarations, topRules, type Declaration } from './css';
import { uncommented } from './cssstring';
import { lineNumbersCss, type ClipPart, type LineNumbers, type NoteArea, MARGIN_BOXES, type MarginSide, pageKind, pagePseudo, pageSize, parseClip, type ContentPart, type MarginBoxName, type PageBorder, type PageKind, type PageSetup } from './page';
import { PX_PER_MM, PX_PER_PT } from './style';
import { quoted } from './cssstring';
import { familyCss } from './styles';

/** What each margin box says. One that is not here is empty. */
export type PageBoxes = Partial<Record<MarginBoxName, ContentPart[]>>;
export interface PageMargins { top: number; right: number; bottom: number; left: number }

/** The page as one sees it in a window: px. */
export interface PageForm {
  width: number;
  height: number;
  /** Of a right page, and of every page unless `mirrored`. A right page is bound on its left, in both directions. */
  margins: PageMargins;
  /** A left page has the sides the other way round. */
  mirrored: boolean;
  right: PageBoxes;
  left: PageBoxes;
  first: PageBoxes;
  /** The side the first page is on: with nothing of its own it is as the others of that side. */
  firstRight: boolean;
  /** The margins of the first page that are not those of the others (a letterhead). They stay when the others change. */
  firstMargins: Partial<PageMargins>;
  /** The line around the pages, and around the first one. Null: none. */
  border: PageBorder | null;
  firstBorder: PageBorder | null;
  /** The color of the paper. Null: white, and nothing is printed. */
  background: string | null;
  /** How far past the edge it is printed, to be cut off, px. Of the whole document. */
  bleed: number;
  /** The numbers of footnotes start again on each page. Of the whole document. */
  noteRestart: boolean;
  /** The line above the footnotes, and what stands on it. */
  noteLine: NoteLineForm;
  /** The boxes of a page with nothing of the text on it, before one that asks for its side. Null: as any other's. */
  blank: PageBoxes | null;
  /** The columns of the notes. */
  noteColumns: NoteColumnsForm;
  /** The areas of notes of several kinds, from the top; the ordinary one is not told of when it is last. None: all notes are of one kind. */
  noteAreas: NoteAreaForm[];
  /** Where the text stands in the height of the page. */
  align: 'start' | NonNullable<PageKind['align']>;
  /** All of the text on its side: turned clockwise (90) or the other way (270). */
  turn: 0 | 90 | 270;
  /** The numbers beside the lines. Null: none. */
  lineNumbers: LineNumbers | null;
}
/** `length`: 'third' of the column at the side where notes start, as with nothing said; 'other' is of the file's own, and stays. `line`: null for none. */
/** `count` 1: the notes are as wide as the text. */
/** An area of notes: whether it stands beside the one before it, in how many columns, and what stands on its line. */
export interface NoteAreaForm { name: string; beside: boolean; columns: number; says: ContentPart[]; look?: NoteLook; /** It stands around the text, one of the first two: this wide beside it, px; null: a share of the page. */ around?: { width: number | null }; /** It stands in the margin of the page, this wide and this far from the text, px. */ margin?: { side: MarginSide; width: number; gap: number } }
export interface NoteColumnsForm { count: number; gap: number }
export interface NoteLineForm { line: { width: number; color: string; style?: string } | null; length: 'third' | 'full' | 'center' | 'other'; says: ContentPart[]; side: 'left' | 'center' | 'right'; rtl: boolean; look?: NoteLook }
/** The rest of what an area of notes looks like, as `@footnote` says it: the room above its line and below it, the line's cut when it is of the file's own, and the letters of what stands on it. No pane changes it; a page made again from its form keeps it. */
export type NoteLook = Readonly<Record<string, string>>;
export type PageEdit = Partial<PageForm>;

const NOTES = 'aside[role="doc-footnote"]', RUN = 'footnote-display';
/** Which notes of the document share a line, as its stylesheet says for all of them: the last rule has the last word. */
export type NoteRun = 'block' | 'compact' | 'inline';
export function noteRunOf(css: readonly string[]): NoteRun {
  let run: NoteRun = 'block';
  for (const sheet of css) for (const r of topRules(sheet)) if (/\baside\b/.test(r.prelude)) for (const d of parseDeclarations(r.body)) if (d.property === RUN && /^(block|compact|inline)$/.test(d.value)) run = d.value as NoteRun;
  return run;
}
/** The stylesheet with this said for all of them. */
export function withNoteRun(css: readonly string[], run: NoteRun): string[] {
  const out = css.map((sheet) => {
    let s = sheet;
    for (const r of topRules(sheet).reverse()) {
      if (!/\baside\b/.test(r.prelude)) continue;
      const all = parseDeclarations(r.body), rest = all.filter((d) => d.property !== RUN);
      if (rest.length === all.length) continue;
      s = rest.length ? `${s.slice(0, r.open + 1)} ${rest.map((d) => `${d.property}: ${d.value}${d.important ? ' !important' : ''};`).join(' ')} ${s.slice(r.close)}` : `${s.slice(0, r.start)}${s.slice(r.close + 1).replace(/^\n/, '')}`;
    }
    return s;
  });
  if (run === 'block') return out;
  const last = Math.max(0, out.length - 1);
  out[last] = `${(out[last] ?? '').replace(/\s*$/, '')}\n${NOTES} { ${RUN}: ${run}; }\n`;
  return out;
}

/** Between the columns of notes, when nobody said how much. */
const NOTE_GAP = 12 * PX_PER_PT;
/** Above the line of the notes and below it, when the file does not say. */
const NOTE_ABOVE = 7.5 * PX_PER_PT, NOTE_BELOW = 4 * PX_PER_PT;
const near = (a: number, b: number) => Math.abs(a - b) < 0.05;
const SIDES = ['top', 'right', 'bottom', 'left'] as const;
const marginsOf = (k: PageKind): PageMargins => ({ top: k.margin.top ?? 0, right: k.margin.right ?? 0, bottom: k.margin.bottom ?? 0, left: k.margin.left ?? 0 });
const CENTERED = '0 1fr 33.333% 1fr';
const third = (rtl: boolean) => (rtl ? '0 1fr 33.333%' : '33.333%');
const clipCss = (clip: readonly ClipPart[] | null) => clip?.map((p) => (p.fr !== undefined ? `${p.fr}fr` : p.share !== undefined ? `${+(p.share * 100).toFixed(3)}%` : length(p.px ?? 0))).join(' ') ?? 'none';
/** The letters of what stands on the line. Any of these in a look means there is something there. */
const LETTERS = /^(font|line-height$|color$|padding-(left|right)$)/;
const lookOf = (a: NoteArea | undefined, more: Record<string, string> = {}): NoteLook => {
  const c = a?.content, f = c?.style;
  return {
    'margin-top': length(a?.above ?? NOTE_ABOVE), 'padding-top': length(a?.below ?? NOTE_BELOW), ...more,
    ...(c && f && { 'font-family': familyCss(f.fontFamily), 'font-size': length(f.fontSize), 'font-weight': String(f.fontWeight), 'font-style': f.fontStyle, 'font-kerning': f.fontKerning ?? 'auto', 'line-height': length(c.lineHeight), color: f.color, 'padding-left': length(c.gap.left), 'padding-right': length(c.gap.right) }),
  };
};
/** What `next` says otherwise than `old`, for something on the line or for none. The letters are said together: the file may have them in one `font`. */
const newLook = (old: NoteLook | undefined, next: NoteLook | undefined, says: boolean): [string, string][] => {
  const all = Object.entries(next ?? {}), other = ([k, v]: [string, string]) => old?.[k] !== v, letters = says && all.some((e) => LETTERS.test(e[0]) && other(e));
  return all.filter((e) => (LETTERS.test(e[0]) ? letters : other(e)));
};
const lineCss = (line: NoteLineForm['line']) => (line ? `${length(line.width)} ${line.style ?? 'solid'} ${line.color}` : 'none');
const noteLineOf = ({ notes: a }: PageKind, rtl: boolean): NoteLineForm => {
  const at = a?.clip === undefined || JSON.stringify(a.clip) === JSON.stringify(parseClip(third(rtl))) ? 'third' : !a.clip ? 'full' : JSON.stringify(a.clip) === JSON.stringify(parseClip(CENTERED)) ? 'center' : 'other';
  return { line: !a ? { width: 0.5 * PX_PER_PT, color: '#000' } : a.line.width > 0 ? a.line : null, length: at, says: a?.content?.parts ?? [], side: a?.content?.align ?? 'center', rtl, look: lookOf(a, at === 'other' ? { 'border-top-clip': clipCss(a!.clip!) } : {}) };
};
const areaLook = (a: NoteArea, rtl: boolean) => lookOf(a, { 'border-top': lineCss(a.line.width > 0 ? a.line : null), 'border-top-clip': a.clip === undefined ? third(rtl) : clipCss(a.clip) });
const areasOf = ({ areas: a }: PageKind, rtl: boolean): NoteAreaForm[] => {
  const all = a?.rows.flatMap((r) => r.map((name, i): NoteAreaForm => ({ name, beside: i > 0, columns: a.of[name].columns?.count ?? 1, says: a.of[name].content?.parts ?? [], look: areaLook(a.of[name], rtl) }))) ?? [];
  a?.around?.names.forEach((_n, i) => { all[i] = { ...all[i], beside: false, columns: 1, says: [], around: { width: a.around!.widths[i] ?? null } }; });
  if (all.length && all[all.length - 1].name === 'footnote' && !all[all.length - 1].beside) all.pop();
  for (const [name, margin] of Object.entries(a?.margin ?? {})) all.push({ name, beside: false, columns: 1, says: [], look: areaLook(a!.of[name], rtl), margin });
  return all;
};
const boxesOf = (k: PageKind): PageBoxes => Object.fromEntries(k.boxes.filter((b) => b.parts.length).map((b) => [b.name, b.parts]));

/** `firstRight`: the first page (of the section, with a name) is a right one. `name`: of the pages of a section, whose first page is the first of that name. `opens`: the section opens the document. */
export function pageForm(setup: PageSetup, firstRight: boolean, name?: string, opens = name === undefined): PageForm {
  const kind = (first: boolean, right: boolean) => pageKind(setup, first && opens, right, name, first);
  const r = marginsOf(kind(false, true)), l = marginsOf(kind(false, false)), first = marginsOf(kind(true, firstRight)), like = firstRight ? r : l;
  return {
    ...pageSize(setup, name), margins: r, mirrored: !near(r.left, r.right) && near(l.left, r.right) && near(l.right, r.left),
    right: boxesOf(kind(false, true)), left: boxesOf(kind(false, false)), first: boxesOf(kind(true, firstRight)), firstRight, blank: ((k) => (k ? boxesOf(k) : null))(((name !== undefined && setup.named[name]) || setup.kinds).blankLeft),
    firstMargins: Object.fromEntries(SIDES.filter((k) => !near(first[k], like[k])).map((k) => [k, first[k]])),
    border: kind(false, firstRight).border ?? null, firstBorder: kind(true, firstRight).border ?? null, background: kind(false, true).background ?? null, noteRestart: !!setup.noteRestart, bleed: setup.bleed ?? 0, noteLine: noteLineOf(kind(false, true), setup.direction === 'rtl'), noteColumns: kind(false, true).notes?.columns ?? { count: 1, gap: kind(false, true).areas?.gap ?? NOTE_GAP }, noteAreas: areasOf(kind(false, true), setup.direction === 'rtl'),
    align: kind(false, true).align ?? 'start', turn: kind(false, true).turn ?? 0, lineNumbers: kind(false, true).lineNumbers ?? null,
  };
}

interface Box { name: string; decls: Declaration[] }
interface PageRule { sheet: number; open: number; close: number; sel: NonNullable<ReturnType<typeof pagePseudo>>; decls: Declaration[]; boxes: Box[]; changed?: boolean; added?: boolean }


function pageRules(sheets: string[]): PageRule[] {
  return sheets.flatMap((text, sheet) => topRules(text).flatMap((r): PageRule[] => {
    const sel = /^@page\b/i.test(r.prelude) ? pagePseudo(r.prelude.slice(5)) : null;
    if (!sel) return [];
    const inside = topRules(r.body);
    let own = r.body;
    for (const b of [...inside].reverse()) own = own.slice(0, b.start) + own.slice(b.close + 1);
    return [{ sheet, open: r.open, close: r.close, sel, decls: parseDeclarations(uncommented(own)), boxes: inside.map((b) => ({ name: b.prelude.slice(1).trim().replace(/\s+/g, ' ').toLowerCase(), decls: parseDeclarations(uncommented(b.body)) })) }];
  }));
}

const said = (ds: Declaration[]) => ds.map((d) => `${d.property}: ${d.value}${d.important ? ' !important' : ''};`).join(' ');
const bodyOf = (r: PageRule) => ` ${[said(r.decls), ...r.boxes.map((b) => `@${b.name} { ${said(b.decls)} }`)].filter(Boolean).join('\n  ')} `;
const nameOf = (s: PageRule['sel']) => `@page${s.name || s.first || s.side || s.blank ? ' ' : ''}${s.name ?? ''}${s.first ? ':first' : ''}${s.opens ? `:nth(1 of ${s.name})` : ''}${s.blank ? ':blank' : ''}${s.side ? `:${s.side}` : ''}`;

/** Rules at places of a stylesheet's texts, put instead of what is there. */
const spliced = (css: string[], at: { sheet: number; from: number; to: number; text: string }[]) => { const out = [...css]; for (const x of at.sort((a, b) => b.sheet - a.sheet || b.from - a.from)) out[x.sheet] = out[x.sheet].slice(0, x.from) + x.text + out[x.sheet].slice(x.to); return out; };
/** The pages of `to` are as those of `from` are now, and may become others. */
export function copyPage(css: string[], from: string, to: string): string[] {
  return spliced(css, pageRules(css).filter((r) => r.sel.name === from).map((r) => ({ sheet: r.sheet, from: r.close + 1, to: r.close + 1, text: `\n${nameOf({ ...r.sel, name: to })} {${css[r.sheet].slice(r.open + 1, r.close)}}` })));
}
/** The rules of pages no text is on, out. */
export function dropPages(css: string[], used: (name: string) => boolean): string[] { return dropRules(css, (r) => !!r.sel.name && !used(r.sel.name)); }
function dropRules(css: string[], out: (r: PageRule) => boolean): string[] {
  return spliced(css, pageRules(css).filter(out).map((r) => { const s = css[r.sheet], from = s.lastIndexOf('@page', r.open), own = s[from - 1] === '\n'; return { sheet: r.sheet, from: own ? from - 1 : from, to: r.close + 1, text: '' }; }));
}
/** The names the stylesheet has pages for. */
export const pageNames = (css: string[]): Set<string> => new Set(pageRules(css).flatMap((r) => (r.sel.name ? [r.sel.name] : [])));

/** `content` of a margin box. */
export const contentCss = (parts: ContentPart[]): string => parts.map((p) => {
  if ('text' in p) return quoted(p.text);
  if ('counter' in p) return `counter(${p.counter}${p.style === 'decimal' ? '' : `, ${p.style}`})`;
  if ('count' in p) return `counter(${p.count}${p.style === 'decimal' ? '' : `, ${p.style}`})`;
  if ('string' in p) return `string(${p.string}${p.which === 'first' ? '' : `, ${p.which}`})`;
  if ('word' in p) return `pagehtml-first-word(${p.word})`;
  if ('element' in p) return `element(${p.element})`;
  return 'content()';
}).join(' ');

const length = (px: number) => { const mm = +(px / PX_PER_MM).toFixed(3), pt = +(px / PX_PER_PT).toFixed(3); return !mm ? '0' : String(mm).length <= String(pt).length ? `${mm}mm` : `${pt}pt`; };
const same = (a: ContentPart[] | undefined, b: ContentPart[] | undefined) => JSON.stringify(a?.length ? a : null) === JSON.stringify(b?.length ? b : null);

/** What `--pagehtml-page-border` and its sides say. */
export const borderCss = (b: PageBorder | null): Record<string, string> => {
  const side = (s: PageBorder['top']) => (s ? `${length(s.at)} ${s.line ? `${length(s.line.width)} ${s.line.art ?? s.line.style ?? 'solid'} ${s.line.color}` : '0 none'}` : 'none');
  const all = SIDES.map((k) => side(b?.[k]));
  return all.every((x) => x === all[0]) ? { '--pagehtml-page-border': all[0] } : Object.fromEntries(SIDES.map((k, i) => [`--pagehtml-page-border-${k}`, all[i]]));
};

/**
 * The stylesheet with another page. `was`: the page as it is. `font`: what a new margin box is
 * written in; one that is there keeps its look. `name`: the pages of a section, and no others.
 */
export function changePage(css: string[], was: PageForm, edit: PageEdit, font: Record<string, string>, name: string | null = null): string[] {
  const every = pageRules(css), rules = every.filter((r) => !r.sel.blank && (name === null || r.sel.name === name)), now: PageForm = { ...was, ...edit };
  const is = (first: boolean, side: 'left' | 'right' | null) => (r: PageRule) => (r.sel.name ?? null) === name && (name === null ? r.sel.first : r.sel.opens) === first && (name === null || !r.sel.first) && r.sel.side === side;
  /** The rule of a kind of page, made when there is none: the last one, which has the last word. */
  const rule = (first: boolean, side: 'left' | 'right' | null): PageRule => {
    let r = rules.filter(is(first, side)).pop();
    if (!r) { r = { sheet: -1, open: 0, close: 0, sel: { name, first: name === null && first, opens: name !== null && first, blank: false, side }, decls: [], boxes: [], added: true }; rules.push(r); every.push(r); }
    r.changed = true;
    return r;
  };
  const drop = (from: PageRule[], test: (d: Declaration) => boolean) => { for (const r of from) if (r.decls.some(test)) { r.decls = r.decls.filter((d) => !test(d)); r.changed = true; } };

  // Of the whole document: the sections take it too.
  if ((!near(now.width, was.width) || !near(now.height, was.height))) {
    const size = (d: Declaration) => d.property === 'size';
    drop(rules, size);
    rule(false, null).decls.unshift({ property: 'size', value: `${length(now.width)} ${length(now.height)}`, important: false });
  }
  const m = now.margins, own = now.firstMargins;
  if (now.mirrored !== was.mirrored || SIDES.some((k) => !near(m[k], was.margins[k]) || !near(own[k] ?? -1e6, was.firstMargins[k] ?? -1e6))) {
    drop(rules, (d) => /^margin(-|$)/.test(d.property));
    const say = (x: PageMargins) => ({ property: 'margin', value: [x.top, x.right, x.bottom, x.left].map(length).join(' '), important: false });
    rule(false, null).decls.push(say(m));
    if (now.mirrored && !near(m.left, m.right)) rule(false, 'left').decls.push(say({ ...m, left: m.right, right: m.left }));
    for (const k of SIDES) if (own[k] !== undefined) rule(true, null).decls.push({ property: `margin-${k}`, value: length(own[k]), important: false });
  }
  if (JSON.stringify([now.border, now.firstBorder]) !== JSON.stringify([was.border, was.firstBorder])) {
    drop(rules, (d) => d.property.startsWith('--pagehtml-page-border'));
    const say = (r: PageRule, b: PageBorder | null) => { for (const [property, value] of Object.entries(borderCss(b))) r.decls.push({ property, value, important: false }); };
    // A section's page also says that there is none, for the document's may have one.
    if (now.border || name !== null) say(rule(false, null), now.border);
    if (JSON.stringify(now.border) !== JSON.stringify(now.firstBorder)) say(rule(true, null), now.firstBorder);
  }
  if (now.background !== was.background) {
    drop(rules, (d) => d.property === 'background-color');
    if (now.background || name !== null) rule(false, null).decls.push({ property: 'background-color', value: now.background ?? 'transparent', important: false });
  }
  if (!near(now.bleed, was.bleed)) {
    drop(every, (d) => d.property === 'bleed');
    if (now.bleed) { let r = every.find((x) => !x.sel.name && !x.sel.first && !x.sel.side && !x.sel.blank && !x.sel.opens); if (!r) { r = { sheet: -1, open: 0, close: 0, sel: { name: null, first: false, opens: false, blank: false, side: null }, decls: [], boxes: [], added: true }; every.push(r); rules.push(r); } r.decls.push({ property: 'bleed', value: length(now.bleed), important: false }); r.changed = true; }
  }
  // Of every page of it: a first or a left one has no other.
  const whole = (property: string, value: string, none: boolean) => { drop(rules, (d) => d.property === property); if (!none || name !== null) rule(false, null).decls.push({ property, value, important: false }); };
  if (now.align !== was.align) whole('align-content', now.align === 'justify' ? 'space-between' : now.align, now.align === 'start');
  if (now.turn !== was.turn) whole('writing-mode', now.turn === 90 ? 'vertical-rl' : now.turn ? 'sideways-lr' : 'horizontal-tb', !now.turn);
  if (JSON.stringify(now.lineNumbers) !== JSON.stringify(was.lineNumbers)) whole('--pagehtml-line-numbers', lineNumbersCss(now.lineNumbers, length), !now.lineNumbers);
  if (now.noteRestart !== was.noteRestart) {
    drop(every, (d) => d.property === 'counter-reset');
    if (now.noteRestart) { const r = every.find((x) => !x.sel.name && !x.sel.first && !x.sel.side); if (r) { r.decls.push({ property: 'counter-reset', value: 'footnote', important: false }); r.changed = true; } else rule(false, null).decls.push({ property: 'counter-reset', value: 'footnote', important: false }); }
  }
  const dress = (put: (test: RegExp, decls: [string, string][]) => void, look: [string, string][]) => {
    if (!look.length) return;
    const own = look.map(([k]) => (k === 'border-top' ? 'border(-top)?(-(width|style|color))?' : k === 'border-top-clip' ? 'border(-top)?-clip' : k));
    put(new RegExp(`^(${own.join('|')}${look.some(([k]) => k === 'font-family') ? '|font' : ''})$`), look);
  };
  if (JSON.stringify(now.noteAreas) !== JSON.stringify(was.noteAreas)) {
    // Those around the text are said before the others, those of the margin after them.
    const circle = now.noteAreas.filter((a) => a.around).map((a) => a.name);
    const rows = now.noteAreas.filter((a) => !a.margin && !a.around).reduce<string[]>((t, a, i) => (a.beside && i ? [...t.slice(0, -1), `${t[t.length - 1]} ${a.name}`] : [...t, a.name]), []);
    rows.push(...now.noteAreas.flatMap((a) => (a.margin ? [`margin(${a.name}${a.margin.side === 'outer' ? '' : ` ${a.margin.side}`})`] : [])));
    if (circle.length) rows.unshift(`around(${circle.join(' ')})`);
    whole('--pagehtml-note-areas', rows.join(', ') || 'none', !rows.length);
    for (const a of new Map([...was.noteAreas, ...now.noteAreas].map((x) => [x.name, x])).values()) {
      const old = was.noteAreas.find((x) => x.name === a.name), next = now.noteAreas.find((x) => x.name === a.name), box = `footnote ${a.name}`;
      if (a.name === 'footnote' || JSON.stringify([old?.columns, old?.says, old?.margin, old?.around, old?.look]) === JSON.stringify([next?.columns, next?.says, next?.margin, next?.around, next?.look ?? old?.look])) continue;
      const put = (test: RegExp, decls: [string, string][]) => {
        for (const r of rules) for (const b of r.boxes) if (b.name === box) { b.decls = b.decls.filter((d) => !test.test(d.property)); r.changed = true; }
        if (!decls.length) return;
        const r = rule(false, null);
        let b = r.boxes.find((x) => x.name === box);
        if (!b) r.boxes.push((b = { name: box, decls: [] }));
        b.decls.push(...decls.map(([property, value]) => ({ property, value, important: false })));
      };
      if (!next) put(/./, []);
      else if (next.margin) put(/^(width|column(s|-count|-gap)|content|font.*|color)$/, [['width', length(next.margin.width)], ['column-gap', length(next.margin.gap)]]);
      else if (next.around) put(/^(width|column(s|-count|-gap)|content|font.*|color)$/, next.around.width ? [['width', length(next.around.width)]] : []);
      else {
        if (old?.margin || old?.around) put(/^(width|column-gap)$/, []);
        if ((old?.columns ?? now.noteColumns.count) !== next.columns) put(/^column(s|-count)$/, [['columns', String(next.columns)]]);
        if (!same(old?.says, next.says)) { const dressed = every.some((r) => r.boxes.some((b) => b.name === box && b.decls.some((d) => d.property.startsWith('font')))); put(/^content$/, next.says.length ? [['content', contentCss(next.says)], ...(dressed ? [] : Object.entries(font))] : [['content', 'none']]); }
      }
      // The look comes last: it is all of it said, and a new font above is only for what had none.
      if (next) dress(put, newLook(old?.look, next.look, next.says.length > 0));
      for (const r of rules) r.boxes = r.boxes.filter((b) => b.name !== box || b.decls.length);
    }
  }
  const lineToo = JSON.stringify(now.noteLine) !== JSON.stringify(was.noteLine), columnsToo = JSON.stringify(now.noteColumns) !== JSON.stringify(was.noteColumns);
  if (lineToo || columnsToo) {
    const { line, length: long, says, side } = now.noteLine, old = was.noteLine;
    // What changed is said once, for every page of it; the rest of the area stays as the file has it.
    const put = (test: RegExp, decls: [string, string][]) => {
      for (const r of rules) for (const b of r.boxes) if (b.name === 'footnote' && b.decls.some((d) => test.test(d.property))) { b.decls = b.decls.filter((d) => !test.test(d.property)); r.changed = true; }
      if (!decls.length) return;
      const r = rule(false, null);
      let b = r.boxes.find((x) => x.name === 'footnote');
      if (!b) r.boxes.push((b = { name: 'footnote', decls: [] }));
      b.decls.push(...decls.map(([property, value]) => ({ property, value, important: false })));
    };
    if (columnsToo) { const { count, gap } = now.noteColumns; put(/^column(s|-count|-gap)$/, count > 1 ? [['columns', String(count)], ['column-gap', length(gap)]] : [...(name !== null ? [['columns', '1'] as [string, string]] : []), ...(near(gap, NOTE_GAP) ? [] : [['column-gap', length(gap)] as [string, string]])]); }
    if (JSON.stringify(line) !== JSON.stringify(old.line)) put(/^border(-top)?(-(width|style|color))?$/, [['border-top', lineCss(line)]]);
    if (long !== old.length && long !== 'other') put(/^border(-top)?-clip$/, long === 'full' ? [['border-top-clip', 'none']] : long === 'center' ? [['border-top-clip', CENTERED]] : name !== null ? [['border-top-clip', third(now.noteLine.rtl)]] : []);
    if (!same(says, old.says) || side !== old.side) {
      const dressed = every.some((r) => r.boxes.some((b) => b.name === 'footnote' && b.decls.some((d) => d.property.startsWith('font'))));
      put(/^(content|text-align)$/, says.length ? [['content', contentCss(says)], ...(side === 'center' ? [] : [['text-align', side] as [string, string]]), ...(dressed ? [] : Object.entries(font))] : name !== null ? [['content', 'none']] : []);
    }
    dress(put, newLook(old.look, now.noteLine.look, says.length > 0).filter(([k]) => k !== 'border-top-clip' || long === 'other'));
    for (const r of rules) if (r.boxes.some((b) => b.name === 'footnote' && !b.decls.length)) r.boxes = r.boxes.filter((b) => b.name !== 'footnote' || b.decls.length);
  }
  for (const at of MARGIN_BOXES) {
    if (same(now.right[at], was.right[at]) && same(now.left[at], was.left[at]) && same(now.first[at], was.first[at])) continue;
    // The look it has, or that another one has.
    const looks = every.flatMap((r) => r.boxes.filter((b) => !/^footnote\b/.test(b.name)).map((b) => ({ r, b, look: b.decls.filter((d) => d.property !== 'content') }))).filter((x) => x.look.length);
    const look = (looks.find((x) => (x.r.sel.name ?? null) === name && x.b.name === at) ?? looks.find((x) => !x.r.sel.name && x.b.name === at) ?? looks.find((x) => x.b.name === at))?.look
      // Of another box, without where it stands in it: that is by its own name.
      ?? looks[0]?.look.filter((d) => !/^(text-align|vertical-align)$/.test(d.property)) ?? Object.entries(font).map(([property, value]) => ({ property, value, important: false }));
    for (const r of rules) if (r.boxes.some((b) => b.name === at)) { r.boxes = r.boxes.filter((b) => b.name !== at); r.changed = true; }
    // A head of paragraphs starts half an inch from the edge of the paper, as in Word: under the line around the page.
    const side = at.split('-')[0], stands = [{ property: 'vertical-align', value: side, important: false }, { property: `padding-${side}`, value: '36pt', important: false }];
    const lookFor = (parts: ContentPart[]) => (/^(top|bottom)-/.test(at) && parts.some((x) => typeof x === 'object' && 'element' in x) && !look.some((d) => d.property === `padding-${side}`) ? [...look.filter((d) => d.property !== 'vertical-align'), ...stands] : look);
    const put = (r: PageRule, parts: ContentPart[] | undefined) => r.boxes.push({ name: at, decls: [{ property: 'content', value: parts?.length ? contentCss(parts) : 'none', important: false }, ...(parts?.length ? lookFor(parts) : [])] });
    const { right, left, first } = { right: now.right[at], left: now.left[at], first: now.first[at] };
    // A section's page also says that there is nothing: the document's may have something.
    if (right?.length || name !== null) put(rule(false, null), right);
    if (!same(left, right)) put(rule(false, 'left'), left);
    if (!same(first, now.firstRight ? right : left)) put(rule(true, null), first);
  }

  // A page with nothing on it. Of the whole document: of the sections with pages of their own too, whose name outweighs `:blank`.
  if (JSON.stringify(now.blank) !== JSON.stringify(was.blank)) {
    const of = name === null ? [null, ...new Set(every.flatMap((r) => (r.sel.name ? [r.sel.name] : [])))] : [name], mine = every.filter((r) => r.sel.blank && of.includes(r.sel.name));
    for (const r of mine) { r.boxes = r.boxes.filter((b) => /^footnote\b/.test(b.name)); r.changed = true; }
    const under = name !== null && every.some((r) => r.sel.blank && !r.sel.name), boxes = now.blank ?? (under ? now.left : null);
    if (boxes) for (const n of of) {
      let r = mine.find((x) => x.sel.name === n && !x.sel.side && !x.sel.first && !x.sel.opens);
      if (!r) every.push((r = { sheet: -1, open: 0, close: 0, sel: { name: n, first: false, opens: false, blank: true, side: null }, decls: [], boxes: [], added: true }));
      r.changed = true;
      for (const at of MARGIN_BOXES) {
        const parts = boxes[at], look = every.flatMap((x) => (x === r ? [] : x.boxes.filter((b) => b.name === at).map((b) => b.decls.filter((d) => d.property !== 'content')))).find((x) => x.length) ?? Object.entries(font).map(([property, value]) => ({ property, value, important: false }));
        r.boxes.push({ name: at, decls: [{ property: 'content', value: parts?.length ? contentCss(parts) : 'none', important: false }, ...(parts?.length ? look : [])] });
      }
    }
  }

  const out = [...css], more: string[] = [];
  const text = (r: PageRule) => `${nameOf(r.sel)} {${bodyOf(r)}}`;
  const order = (s: PageRule['sel']) => (s.blank ? 3 : s.first || s.opens ? 2 : s.side ? 1 : 0);
  for (const r of every.filter((x) => x.added).sort((a, b) => order(a.sel) - order(b.sel))) more.push(text(r));
  const last = every.filter((r) => !r.added).pop();
  for (const r of every.filter((x) => !x.added && (x.changed || (x === last && more.length))).sort((a, b) => b.sheet - a.sheet || b.open - a.open)) {
    const s = out[r.sheet], end = r === last && more.length ? `\n${more.join('\n')}` : '';
    out[r.sheet] = `${s.slice(0, r.open + 1)}${r.changed ? bodyOf(r) : s.slice(r.open + 1, r.close)}}${end}${s.slice(r.close + 1)}`;
  }
  if (!last && more.length) { if (!out.length) out.push(''); out[0] = `\n${more.join('\n')}${out[0].startsWith('\n') ? '' : '\n'}${out[0]}`; }
  return JSON.stringify(now.blank) === JSON.stringify(was.blank) ? out : dropRules(out, (r) => r.sel.blank && !r.decls.length && !r.boxes.length);
}
