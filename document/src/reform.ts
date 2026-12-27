// The look of blocks after an edit of formatting, or at a new place: the document's
// stylesheet says it, by the one path there is. The blocks are written with the elements around
// them (serialize.ts), read again (html.ts), and take what was read. A block's margins meet its
// neighbour's and a list numbers its items, so a block is read among its neighbours.
import { isEndnote } from './roles';
import { parse, parseFragment, serializeOuter } from 'parse5';
import { parseDeclarations, topRules } from './css';
import { Dresser, Look, type Frame } from './dress';
import { runningNodes } from './heads';
import { readTree, type HtmlNode } from './html';
import { styleId, withWrap, type Block, type BlockFormat, type CellPos, type Doc, type InlineStyle, type ListMark, type Run, type SourceTree, type TablePos, type Wrap } from './model';
import { cleanNumbers, elementOf, madeNotes, mainTree, seatOf, SPACE, writeDoc } from './serialize';
import type { Cascade, Element } from './style';
import { tableStylesOf } from './tablestyles';
import { carryParts, madeTables, rootOf, textCells } from './tableparts';
import { Counters, renumber } from './tabs';

type Node = HtmlNode & { parentNode?: Node | null };
type Read = Omit<Block, 'id' | 'version'>;

type Around = Pick<TablePos, 'marginBefore' | 'marginAfter' | 'breakBefore' | 'above'>;
/** What a change of formatting may change in a block: kept, to take it back exactly. */
export type Look1 = Pick<Block, 'id' | 'type' | 'dir' | 'format' | 'runs' | 'cell' | 'multicol' | 'element' | 'list'> & {
  /** The space around the table that starts at this block, when that is what changed. The table stays the one its cells are in. */
  around?: Around;
  /** The same around the columns that start at it. */
  aroundColumns?: Around;
};

const aroundOf = (t: Around | undefined): Around | undefined => t && { marginBefore: t.marginBefore, marginAfter: t.marginAfter, breakBefore: t.breakBefore, above: (t as TablePos).above };
const tableOf = (b: Pick<Block, 'cell'>) => b.cell && rootOf(b.cell);
const otherAround = (t: Around, u: Around) => t.marginBefore !== u.marginBefore || t.marginAfter !== u.marginAfter || t.breakBefore !== u.breakBefore || t.above !== u.above;
function putAround(at: Around | undefined, to: Around) {
  if (!at) return;
  const t = Object.assign(at, { marginBefore: to.marginBefore, marginAfter: to.marginAfter, breakBefore: to.breakBefore, above: to.above });
  if (!t.breakBefore) delete t.breakBefore;
  if (!t.above) delete t.above;
}

/** `like`: a look of it before, which says what is kept. */
export const lookOf = (b: Block, like?: Look1): Look1 => ({ ...(like?.around && { around: aroundOf(tableOf(b)) }), ...(like?.aroundColumns && { aroundColumns: aroundOf(b.multicol) }), id: b.id, type: b.type, dir: b.dir, format: b.format, runs: b.runs?.map((r) => ({ ...r })), cell: b.cell, multicol: b.multicol, element: b.element, list: b.list });

/** Give blocks the look they had. Returns the look they had now. */
export function restoreLooks(doc: Doc, looks: Look1[]): Look1[] {
  return looks.map((l) => {
    const b = doc.get(l.id), was = lookOf(b, l);
    const { id: _i, around, aroundColumns, ...rest } = l;
    Object.assign(b, rest, { runs: l.runs?.map((r) => ({ ...r })) });
    for (const k of ['cell', 'multicol', 'element', 'list', 'runs'] as const) if (b[k] === undefined) delete b[k];
    if (around) putAround(tableOf(b), around);
    if (aroundColumns) putAround(b.multicol, aroundColumns);
    b.version++;
    return was;
  });
}


/** The outermost list around a node. */
function listOf(n: Node | null | undefined): Node | null {
  let out: Node | null = null;
  for (; n; n = n.parentNode) if (isEndnote(n)) break; else if (n.tagName === 'ol' || n.tagName === 'ul') out = n;
  return out;
}

/** The room at the left and at the right of the text of a cell: of one on its side, what is above it and below it. */
const sidesOf = (c: CellPos): [number, number] => (c.turn === 90 ? [c.paddingTop, c.paddingBottom] : c.turn ? [c.paddingBottom, c.paddingTop] : [c.paddingLeft, c.paddingRight]);

/**
 * Compute these blocks, and the one after each, from the stylesheet. `as`: elements some of
 * them have from now on; what their text has of its own is told against the element they had.
 * Returns the look they had, of those that changed.
 */
export function reform(doc: Doc, ids: Iterable<number>, as?: Map<number, Wrap>, into?: Map<number, ListMark | null | undefined>, cascade?: Cascade, cells?: Map<number, CellPos>): Look1[] {
  const tree = mainTree(doc);
  if (!tree?.look || !tree.page) return [];
  // Tables that change: the blocks take their cells first, and all of a table is
  // read again, with every table around it and in it.
  const cellOf = new Map<number, { was: Look1 }>();
  if (cells?.size) {
    const roots = new Set([...cells.values()].map(rootOf));
    for (const [id, c] of cells) { const b = doc.get(id); cellOf.set(id, { was: lookOf(b) }); b.cell = c; }
    for (const b of doc.blocks) if (b.cell && b.note === undefined && roots.has(rootOf(b.cell)) && !cellOf.has(b.id)) cellOf.set(b.id, { was: lookOf(b) });
    inPlace(doc, cellOf, cascade ?? tree.look.cascade, tree);
    ids = new Set([...ids, ...cellOf.keys()]);
  }
  const tables = madeTables(doc, tree);
  const inMade = (b: Block | undefined) => { const t = b?.cell && b.note === undefined ? rootOf(b.cell) : undefined; return t && tables.has(t) ? t : undefined; };
  const inFile = (b: Block, t: SourceTree) => stands(b, t) && !inMade(b);
  // The blocks of the flow follow one another, and those of each note apart: all the notes
  // are written at once, one after another.
  const flow = new Set<number>(), noted = new Set<number>(), notes = new Set<string>();
  // One an edit made is written after the block it follows, and is read there.
  const made1 = madeNotes(doc), inFlow = (b: { note?: string }) => b.note === undefined || made1.has(b.note);
  for (const id of ids) { const n = doc.get(id).note; if (inFlow(doc.get(id))) flow.add(id); else { noted.add(id); notes.add(n!); } }
  // Rules that go by the place among the elements around: of the cells of a table, or of anything.
  const placed = stylesheetOf(doc).flatMap((c) => c.match(/[^{},]*:(?:nth|first|last)-child[^{},]*/g) ?? []), byPlace = placed.length > 0, all1 = placed.some((x) => !/\b(?:t[rdh]|t(?:head|body|foot))\b/.test(x));
  const beside = byPlace || stylesheetOf(doc).some((c) => /[+~]/.test(c));
  const out: Look1[] = [], floating = new Map<string, Block[]>();
  for (const b of doc.blocks) if (b.note !== undefined && b.source?.kind === 'float') { const l = floating.get(b.note); if (l) l.push(b); else floating.set(b.note, [b]); }
  for (const want of [flow, noted]) {
    if (!want.size) continue;
    let row = want === flow ? doc.blocks.filter(inFlow) : inNotes(doc.blocks.filter((b) => b.note !== undefined && notes.has(b.note)));
    const floats = new Set(row.filter((b) => b.source?.kind === 'float').map((b) => b.note));
    if (floats.size) {
      for (const id of [...want]) if (floats.has(doc.get(id).note)) { as?.delete(id); into?.delete(id); want.delete(id); }
      row = row.filter((b) => !floats.has(b.note));
    }
    // Where each block stands in the file: at the last one before it with a place of its own.
    // The list of the file it stands in, and the one an edit put it in: both number what follows.
    const lists: unknown[] = [], made: unknown[] = [];
    let at: Node | null = null;
    row.forEach((b, i) => {
      if (want === flow && b.note !== undefined) { lists[i] = at; made[i] = i ? made[i - 1] : null; return; }
      const first = want === flow ? !i : !i || row[i - 1].note !== b.note;
      if (first) at = null;
      if (inFile(b, tree)) at = listOf(b.source!.node as Node);
      // An item an edit made goes with the list before it.
      lists[i] = at;
      made[i] = (into?.has(b.id) ? into.get(b.id) : b.list) ? (first ? b : made[i - 1] ?? lists[i - 1] ?? b) : null;
    });
    // A note called from a cell stands in it.
    const tabs: unknown[] = [];
    row.forEach((b, i) => { tabs[i] = want === flow && b.note !== undefined ? tabs[i - 1] : inMade(b); });
    const linked = (k: number) => (tabs[k] && tabs[k] === tabs[k - 1]) || (lists[k] && lists[k] === lists[k - 1]) || (made[k] && (made[k] === made[k - 1] || made[k] === lists[k - 1]));
    // A note among the paragraphs of the flow is no neighbour of theirs.
    const aside = (k: number) => want === flow && row[k]?.note !== undefined;
    // Nor is a box on the page, or one the text goes beside: the paragraph after it follows the one before it.
    const boxOf = (k: number) => { const t = want === flow && row[k] && row[k].note === undefined ? tableOf(row[k]) : undefined; return t?.place || t?.float ? t : undefined; };
    // The items after one that changes may take other numbers.
    const goal = new Set<number>();
    row.forEach((b, i) => {
      if (!want.has(b.id)) return;
      goal.add(i);
      // One that is no item any more: what followed it in its list counts from the next one.
      const left = !!into?.has(b.id) && !into.get(b.id);
      for (let k = i + 1; k < row.length; k++) { if (goal.has(k)) break; const box = boxOf(k), over = !!box && box !== boxOf(i); if (!over || k === i + 1) goal.add(k); if (!over && !aside(k) && !linked(k) && !(k === i + 1 && left && (made[k] || lists[k]))) break; }
    });
    let done = -1;
    // Writing a piece costs by the length of the document: with many of them, all is one.
    const many = goal.size > 100, last0 = many ? Math.max(...goal) : -1;
    for (const g of [...goal].sort((a, b) => a - b)) {
      if (g <= done) continue;
      let a = Math.max(0, g - 1), z = g;
      while (a > 0 && aside(a)) a--;
      if (many) z = last0;
      while (goal.has(z + 1) || goal.has(z + 2) || goal.has(z + 3)) z++;
      const last = z;
      // What is read after a box, needs what is before the box.
      const past = (k: number) => { const t = boxOf(k); for (let i = g; t && i <= last; i++) if (goal.has(i) && boxOf(i) !== t) return true; return false; };
      while (a > 0 && (aside(a) || past(a))) a--;
      do if (z + 1 < row.length) z++; while (z + 1 < row.length && aside(z));
      while (a > 0 && linked(a)) a--;
      while (z + 1 < row.length && linked(z + 1)) z++;
      while (a > 0 && !inFile(row[a], tree)) a--;
      while (z + 1 < row.length && !row.slice(a, z + 1).some((b) => inFile(b, tree))) z++;
      // A cell looks by its place among the others (`:first-child`, the bands of a table with a style): the table is read whole.
      if (byPlace && want === flow) {
        const t = tableOf(row[a]), u = tableOf(row[z]);
        while (a > 0 && (all1 || (t && (aside(a - 1) || tableOf(row[a - 1]) === t)))) a--;
        while (z + 1 < row.length && (all1 || (u && (aside(z + 1) || tableOf(row[z + 1]) === u)))) z++;
      }
      done = last;
      const some = row.slice(a, z + 1);
      const readAgain = (only: Block[]) => {
        const html = writeDoc(doc, { only, as, lists: into, exact: true });
        const top = ((parse(html) as unknown as HtmlNode).childNodes ?? []).find((n) => n.tagName === 'html')!;
        const read = readTree(top, [], { cascade: cascade ?? tree.look!.cascade, edition: tree.edition ?? 0, page: tree.page!, counters: countersAt(doc, row[a].id, tree.counters) }).blocks;
        return { read, got: read.filter((b) => inFlow(b) === (want === flow)) };
      };
      // A note the file writes between two paragraphs stands between them there: `h2 + p` is not of the one after it.
      const between = want === flow && beside ? doc.blocks.slice(doc.indexOf(some[0].id), doc.indexOf(some[some.length - 1].id)).filter((b) => !inFlow(b) && b.source?.kind !== 'float') : [];
      let again = readAgain(between.length ? doc.blocks.slice(doc.indexOf(some[0].id), doc.indexOf(some[some.length - 1].id) + 1).filter((b) => some.includes(b) || between.includes(b)) : some);
      if (between.length && again.got.length !== some.length) again = readAgain(some);
      const { read, got } = again;
      if (want === noted) inNotes(got);
      // Its tables have the elements they were written from.
      if (got.length === some.length && some.some((b) => cellOf.has(b.id))) carryParts(some.map((b, i) => [cellOf.has(b.id) ? b.cell : undefined, got[i].cell]), true, textCells(tree.sources));
      if (got.length !== some.length) { for (const b of some) { as?.delete(b.id); into?.delete(b.id); } continue; }
      // The groups that a page does not break, by the number they have in the document.
      const groups = new Map<number, number>();
      some.forEach((b, i) => { const x = got[i].format?.breakInsideAvoid, y = b.format?.breakInsideAvoid; if (x !== undefined && y !== undefined && !groups.has(x)) groups.set(x, y); });
      const group = (n: number) => { if (!groups.has(n)) groups.set(n, 1 + Math.max(0, ...doc.blocks.map((b) => b.format?.breakInsideAvoid ?? 0), ...groups.values())); return groups.get(n)!; };
      // The columns they are in are those of the document, which the blocks around them have too.
      const columns = new Map<object, NonNullable<Block['multicol']>>();
      for (const mine of [false, true]) some.forEach((b, i) => { const x = got[i].multicol; if (x && b.multicol && b.note === undefined && cellOf.has(b.id) === mine && !columns.has(x)) columns.set(x, b.multicol); });
      some.forEach((b, i) => {
        // One before `g` had its turn, with what is before it.
        if (a + i < g || !goal.has(a + i)) return;
        const x = got[i], columned = x.multicol;
        if (x.format?.breakInsideAvoid !== undefined) x.format.breakInsideAvoid = group(x.format.breakInsideAvoid);
        if (x.multicol) x.multicol = columns.get(x.multicol) ?? x.multicol;
        // Of a table whose cells share their lines (`border-collapse`) only a part was read, and which cell has the line
        // between two hangs on both: the text stands in its cell as that is in the document.
        if (x.format && x.cell && b.cell?.table.collapsed && !cellOf.has(b.id)) {
          const [l, r] = sidesOf(b.cell), [l1, r1] = sidesOf(x.cell);
          x.format.insetLeft += l - l1; x.format.insetRight += r - r1;
        }
        const cell = cellOf.get(b.id), was = take(doc, b, x, as?.get(b.id), !!cell, into);
        if (was) out.push(cell ? { ...was, format: cell.was.format, runs: cell.was.runs, cell: cell.was.cell } : was);
        cellOf.delete(b.id);
        // A table whose neighbour changed: the space around it, read with what is before it.
        let p = a + i - 1;
        while (p >= a && row[p].note !== undefined) p--;
        const starts = b.cell && b.note === undefined && (p < 0 || (p >= a && !(row[p].cell && rootOf(row[p].cell!) === rootOf(b.cell))));
        const t = starts && !cell && x.cell ? rootOf(b.cell!) : undefined, u = t && rootOf(x.cell!);
        const l = was ?? lookOf(b);
        let moved = false;
        if (t && u && otherAround(t, u)) { l.around = aroundOf(t); putAround(t, u); moved = true; }
        // Columns too.
        const c = !cell && b.note === undefined && (p < 0 || (p >= a && row[p].multicol !== b.multicol)) ? b.multicol : undefined;
        if (c && columned && otherAround(c, columned)) { l.aroundColumns = aroundOf(c); putAround(c, columned); moved = true; }
        if (moved && !was) { out.push(l); b.version++; }
        // A note written in the line has from its paragraph what that gives to all in it.
        if (want === flow && floating.size) for (const r of b.runs ?? []) {
          const mine = r.note !== undefined && floating.get(r.note), its = mine && read.filter((y) => y.note === r.note);
          if (mine && its && mine.length === its.length) mine.forEach((n, k) => { const w = take(doc, n, its[k]); if (w) out.push(w); });
          if (mine) floating.delete(r.note!);
        }
      });
    }
  }
  // One that could not be read stays where it was.
  for (const [id, { was }] of cellOf) { const b = doc.get(id); if (was.cell) b.cell = was.cell; else delete b.cell; }
  return out;
}

/**
 * Text in a table with a style looks by the place of its cell: bold in the head, or in
 * the last row. When its place changes, what it had from the old one is not its own: it takes
 * what the new one says, and only what it says over that stays.
 */
function inPlace(doc: Doc, cells: Map<number, { was: Look1 }>, cascade: Cascade, tree: SourceTree) {
  if (!tableStylesOf(stylesheetOf(doc)).length) return;
  const some = doc.blocks.filter((b) => { const was = cells.get(b.id)?.was.cell; return was && was.table.id === b.cell?.table.id && b.format; });
  if (!some.length) return;
  const held = some.map((b) => ({ runs: b.runs, format: b.format! }));
  // As it would be with nothing of its own.
  for (const b of some) { delete b.runs; b.format = { ...b.format!, base: undefined as never }; }
  let html = '';
  // With one that has a place in the file: a table that was just made has none, and is written by it.
  const by = doc.blocks.find((b) => !cells.has(b.id) && b.note === undefined && stands(b, tree) && !b.cell);
  const all = doc.blocks.filter((b) => cells.has(b.id) || b === by);
  try { html = writeDoc(doc, { only: all, exact: true }); } finally { some.forEach((b, i) => { b.format = held[i].format; if (held[i].runs) b.runs = held[i].runs; }); }
  const top = ((parse(html) as unknown as HtmlNode).childNodes ?? []).find((n) => n.tagName === 'html')!;
  const got = readTree(top, [], { cascade, edition: tree.edition ?? 0, page: tree.page! }).blocks.filter((b) => b.note === undefined);
  if (got.length !== all.length) return;
  const KEYS = ['fontFamily', 'fontSize', 'fontWeight', 'fontStyle', 'color', 'letterSpacing', 'caps'] as const;
  all.forEach((b, i) => {
    const old = b.format?.base, now = got[i].format?.base;
    if (!old || !now || !some.includes(b)) return;
    const turn = KEYS.filter((k) => String(old[k]) !== String(now[k]));
    if (!turn.length) return;
    const over = (s: InlineStyle): InlineStyle => {
      const set = Object.fromEntries(turn.filter((k) => String(s[k]) === String(old[k])).map((k) => [k, now[k]]));
      return Object.keys(set).length ? doc.restyle(s, set) : s;
    };
    b.format = { ...b.format!, base: over(old) };
    b.runs = b.runs?.map((r) => (r.image ? r : { ...r, style: over(r.style) }));
  });
}

/** The numbers of the document over again. Returns the blocks that show another. */
export const renumbered = (doc: Doc): number[] => renumber(doc, mainTree(doc)?.counters, cleanNumbers(doc));

/** The document's counters as they are before a block. */
function countersAt(doc: Doc, id: number, start?: ReadonlyMap<string, number>): Counters {
  const out = new Counters(start, cleanNumbers(doc));
  for (const b of doc.blocks) { if (b.id === id) break; if (b.format?.counters) out.next(b.format.counters); }
  return out;
}

/** Blocks of notes, note by note. */
export const inNotes = <T extends { note?: string }>(bs: T[]): T[] => bs.sort((a, b) => (a.note! < b.note! ? -1 : a.note! > b.note! ? 1 : 0));

/** The classes whose own rules alone differ between two stylesheets; null when more does. */
function changedClasses(was: string[], now: string[]): Set<string> | null {
  const out = new Set<string>();
  if (was.length !== now.length) return null;
  for (let i = 0; i < was.length; i++) {
    if (was[i] === now[i]) continue;
    const a = topRules(was[i]), b = topRules(now[i]);
    const said = (rs: typeof a) => { const m = new Map<string, string>(); for (const r of rs) m.set(r.prelude, `${m.get(r.prelude) ?? ''}{${r.body}}`); return m; };
    const x = said(a), y = said(b);
    // The other rules are the same and in their order. A page's are no paragraph's.
    const page = (p: string) => /^@page\b/i.test(p);
    const rest = (rs: typeof a) => rs.filter((r) => !page(r.prelude) && !/^\.[^\s.:#[>+~,*]+$/.test(r.prelude)).map((r) => `${r.prelude}{${r.body}}`).join('\n');
    const order = (rs: typeof a, other: typeof x) => [...new Set(rs.map((r) => r.prelude))].filter((p) => !page(p) && other.has(p)).join('\n');
    if (rest(a) !== rest(b) || order(a, y) !== order(b, x)) return null;
    for (const p of new Set([...x.keys(), ...y.keys()])) if (!page(p) && x.get(p) !== y.get(p)) out.add(p.slice(1));
  }
  return out;
}

/** The blocks an element of one of these classes is of, in or around. Null: a table or columns are too. */
function blocksOf(doc: Doc, classes: Set<string>): number[] | null {
  const has = (attrs: Wrap['attrs'] | undefined) => !!attrs?.some((a) => a.name === 'class' && a.value.split(/\s+/).some((c) => classes.has(c)));
  const around = new Map<Node, boolean>();
  const up = (n: Node | null | undefined): boolean => {
    if (!n) return false;
    let r = around.get(n);
    if (r === undefined) around.set(n, r = has(n.attrs) || up(n.parentNode));
    return r;
  };
  const out: number[] = [];
  for (const b of doc.blocks) {
    const n = b.source?.node as Node | undefined, outer = up(b.source?.kind === 'element' ? n?.parentNode : n);
    if (outer && (b.cell || b.multicol || b.source?.kind === 'float')) return null;
    if (b.source?.kind === 'float') { if (has(n?.attrs) || b.runs?.some((r) => r.style.wrap?.some((w) => has(w.attrs)))) return null; continue; }
    if (outer || has(elementOf(b)?.attrs) || has(b.list?.li) || b.runs?.some((r) => r.style.wrap?.some((w) => has(w.attrs)))) out.push(b.id);
  }
  // An element with no block in it (an empty heading) still has margins and breaks: those of
  // the blocks on both sides of it.
  const tree = mainTree(doc)!, own = new Map<Node, [number, number]>();
  doc.blocks.forEach((b, i) => { if (stands(b, tree)) { const n = b.source!.node as Node, x = own.get(n); if (x) x[1] = i; else own.set(n, [i, i]); } });
  const add = (from: number, to: number) => { for (let k = Math.max(0, from); k <= Math.min(to, doc.blocks.length - 1); k++) out.push(doc.blocks[k].id); };
  let before = 0, open = false;
  // `parts`: the blocks of the element around, when they are the text between its elements.
  const walk = (n: Node, parts?: [number, number]) => {
    const i = own.get(n), was = before;
    if (i) {
      if (open) add(before, i[0]);
      before = i[0];
      open = false;
      if (doc.blocks[i[0]].source!.kind === 'element') parts = undefined; else parts = i;
    }
    for (const c of n.childNodes ?? []) if (c.tagName) walk(c as Node, parts);
    if (i) before = Math.max(before, i[1]);
    else if (before === was && has(n.attrs)) { if (parts) add(parts[0] - 1, parts[1] + 1); open = true; }
  };
  walk(tree.root as Node);
  if (open) out.push(doc.blocks[before].id);
  return [...new Set(out)];
}
/** The block stands in the file where it was read. */
const stands = (b: Block, tree: SourceTree) => !!b.source && b.source.tree === tree && !b.source.copy;

/** The whole document under another stylesheet. Returns the look every block had that changed, and the page as it was. */
export function reformAll(doc: Doc, css: string[]): { was: Look1[]; css: string[] } {
  const tree = mainTree(doc);
  if (!tree?.look) return { was: [], css: [] };
  const sheets = (tree.sheets ??= []) as Node[];
  while (sheets.length < css.length) sheets.push(newSheet(tree));
  const before = sheets.map(cssOf);
  // The rules of some classes alone: what is not of them stays as it is.
  const classes = changedClasses(before, sheets.map((_, i) => css[i] ?? '')), some = classes && blocksOf(doc, classes);
  if (some) {
    const look = tree.look;
    putCss(doc, css);
    const { cascade } = tree.look;
    // What the text has of its own is told against the rules it had.
    tree.look = look;
    try { return { was: reform(doc, some, undefined, undefined, cascade), css: before }; } finally { tree.look = new Look(cascade, look.root); }
  }
  // The rules are the new ones; what the text has of its own is still told against the old.
  sheets.forEach((n, i) => setCss(n, css[i] ?? ''));
  const top = ((parse(writeDoc(doc, { exact: true })) as unknown as HtmlNode).childNodes ?? []).find((n) => n.tagName === 'html')!;
  const r = readTree(top, [], undefined, { hidden: !!tree.look.cascade.showing });
  tree.look = new Look(r.tree.look!.cascade, tree.look.root);
  tree.page = r.page;
  if (r.tree.counters) tree.counters = r.tree.counters; else delete tree.counters;
  const order = <T extends Read>(bs: T[]) => [...bs.filter((b) => b.note === undefined), ...inNotes(bs.filter((b) => b.note !== undefined))];
  const mine = order([...doc.blocks]), got = order(r.blocks);
  const was: Look1[] = [];
  if (mine.length === got.length) carryParts(mine.map((b, i) => [b.note === undefined ? b.cell : undefined, got[i].cell]), false, textCells(tree.sources));
  if (mine.length === got.length) mine.forEach((b, i) => { const w = take(doc, b, got[i], undefined, true); if (w) was.push(w); });
  return { was, css: before };
}

/** The rules alone, with no block computed: the blocks take back looks they had under them. */
export function putCss(doc: Doc, css: string[]): string[] {
  const tree = mainTree(doc);
  if (!tree?.look) return [];
  const heads = tree.page?.running && tree.look.root ? [...runningNodes(tree.look.root.src as HtmlNode, tree.look).values()].map((n) => serializeOuter(n as never)).join('') : '';
  const sheets = (tree.sheets ?? []) as Node[], before = sheets.map(cssOf);
  sheets.forEach((n, i) => setCss(n, css[i] ?? ''));
  // The head and the body alone: the cascade and the page come from them.
  const top = ((parse(writeDoc(doc, { only: doc.blocks.filter((b) => stands(b, tree) && !b.cell).slice(0, 1), head: true })) as unknown as HtmlNode).childNodes ?? []).find((n) => n.tagName === 'html')!;
  // The running heads too: the page holds what is in them.
  if (heads) { const body = (top.childNodes ?? []).find((n) => n.tagName === 'body')!; body.childNodes = [...(parseFragment(heads).childNodes as unknown as HtmlNode[]), ...(body.childNodes ?? [])]; for (const n of body.childNodes) (n as { parentNode?: unknown }).parentNode = body; }
  const r = readTree(top, [], undefined, { hidden: !!tree.look.cascade.showing });
  tree.look = new Look(r.tree.look!.cascade, tree.look.root);
  tree.page = r.page;
  if (r.tree.counters) tree.counters = r.tree.counters; else delete tree.counters;
  return before;
}

/** A block takes the look it was read with. Returns the one it had, when they differ. */
function take(doc: Doc, b: Block, x: Read, element?: Wrap, whole = false, into?: Map<number, ListMark | null | undefined>): Look1 | undefined {
  const text = x.text.replaceAll(SPACE, ' ');
  if (text !== (b.text || '\n')) return undefined;
  const was = lookOf(b);
  const format: BlockFormat | undefined = x.format && { ...x.format, base: doc.style(x.format.base) };
  const runs = b.text ? cut(doc, b.runs ?? [], x.runs ?? []) : b.runs?.length ? [{ start: 0, end: 0, style: b.runs[0].style.key === b.format?.base.key && format ? format.base : b.runs[0].style }] : b.runs;
  // A table is one: all its cells take the new one, or none.
  const same = !element && !(whole && (b.cell || x.cell || b.multicol || x.multicol)) && !into?.has(b.id) && b.type === x.type && b.dir === x.dir && JSON.stringify(b.format) === JSON.stringify(format)
    && (b.runs ?? []).length === (runs ?? []).length && (b.runs ?? []).every((r, i) => r.start === runs![i].start && r.end === runs![i].end && r.style.key === runs![i].style.key);
  if (same) return undefined;
  b.type = x.type;
  b.dir = x.dir;
  b.format = format;
  if (runs) b.runs = runs;
  if (element) b.element = element;
  if (into?.has(b.id)) { const l = into.get(b.id); if (l === undefined) delete b.list; else b.list = l; }
  if (whole) for (const k of ['cell', 'multicol', 'caption'] as const) { if (x[k]) Object.assign(b, { [k]: x[k] }); else delete b[k]; }
  b.version++;
  return was;
}

/** The styles that were read, on what the runs are: calls, references, images. */
function cut(doc: Doc, old: Run[], read: Run[]): Run[] {
  const out: Run[] = [];
  for (let i = 0, k = 0; i < old.length && k < read.length;) {
    const a = old[i], r = read[k], start = Math.max(a.start, r.start), end = Math.min(a.end, r.end);
    if (end > start) {
      const style = styleId(a.style) === styleId(r.style) ? a.style : a.image ? r.style : doc.style(r.style), last = out[out.length - 1];
      if (last && !a.image && !last.image && last.style === style && last.note === a.note && last.ref === a.ref && last.end === start) last.end = end;
      else out.push({ ...a, start, end, style });
    }
    if (a.end <= r.end) i++; else k++;
  }
  return out;
}

const cssOf = (n: Node) => (n.childNodes ?? []).map((c) => c.value ?? '').join('');
function setCss(n: Node, css: string) {
  n.childNodes = css ? [{ nodeName: '#text', value: css, parentNode: n }] : [];
}
function newSheet(tree: SourceTree): Node {
  const find = (n: Node): Node | undefined => (n.tagName === 'head' ? n : ((n.childNodes ?? []) as Node[]).map(find).find(Boolean));
  const head = find(tree.root as Node)!;
  const n = { nodeName: 'style', tagName: 'style', attrs: [], namespaceURI: 'http://www.w3.org/1999/xhtml', childNodes: [], parentNode: head } as unknown as Node;
  head.childNodes = [...(head.childNodes ?? []), n];
  return n;
}

/** The file's own stylesheet, one text for each of its `style` elements. */
export function stylesheetOf(doc: Doc): string[] {
  return ((mainTree(doc)?.sheets ?? []) as Node[]).map(cssOf);
}

/**
 * A style with something of its own, on text of this block. A line height that is a factor
 * follows a new size, as it does in CSS.
 */
export function restyled(doc: Doc, b: Block, s: InlineStyle, change: Partial<Omit<InlineStyle, 'key' | 'wrap' | 'lineHeight'>>): InlineStyle {
  const size = change.fontSize;
  if (size === undefined || size === s.fontSize) return doc.restyle(loose(s, change), change);
  const frame = frameOf(doc, b);
  const c = frame && new Dresser(mainTree(doc)!.look!).frames([frame], s, () => true).at(-1)!.c;
  const factor = c ? ('factor' in c.lineHeight ? c.lineHeight.factor : null) : s.lineHeight / s.fontSize;
  return doc.restyle(loose(s, change), factor === null ? change : { ...change, lineHeight: factor * size });
}

const SAID: Partial<Record<keyof InlineStyle, string[]>> = {
  fontFamily: ['font-family', '--pagehtml-source-font'], fontSize: ['font-size'], fontWeight: ['font-weight'], fontStyle: ['font-style'], letterSpacing: ['letter-spacing'],
  textDecoration: ['text-decoration', 'text-decoration-line', 'text-decoration-style', 'text-decoration-color', 'text-decoration-thickness', 'text-decoration-skip-spaces'],
  caps: ['text-transform', 'font-variant', 'font-variant-caps'], stretch: ['--pagehtml-letter-width'], rise: ['vertical-align'], outline: ['outline'], shadow: ['text-shadow'], stroke: ['-webkit-text-stroke'], joins: ['font-variant', 'font-variant-ligatures'], figures: ['font-variant', 'font-variant-numeric'], sets: ['font-feature-settings'], marks: ['text-emphasis-style'], marksUnder: ['text-emphasis-position'], color: ['color'], backgroundColor: ['background-color', 'background'],
};
/** The style without what `style` attributes of its elements say of the properties that change: a new color takes the old one's place, not a place inside it. */
export function loose(s: InlineStyle, change: Partial<InlineStyle>): InlineStyle {
  const gone = new Set((Object.keys(change) as (keyof InlineStyle)[]).flatMap((k) => SAID[k] ?? []));
  if (!s.wrap?.some((w) => w.attrs.some((a) => a.name === 'style'))) return s;
  const wrap = s.wrap.flatMap((w) => {
    const attrs = w.attrs.flatMap((a) => {
      if (a.name !== 'style') return [a];
      const decls = parseDeclarations(a.value), left = decls.filter((d) => !gone.has(d.property));
      return left.length === decls.length ? [a] : left.length ? [{ ...a, value: left.map((d) => `${d.property}: ${d.value}${d.important ? ' !important' : ''}`).join('; ') }] : [];
    });
    return w.tag === 'span' && !attrs.length ? [] : [{ ...w, attrs }];
  });
  return withWrap({ ...s }, wrap);
}

/** The element of the file a block stands in, and the one before it. One an edit made stands where the one before it in its text does. */
export function placeOf(doc: Doc, b: Block): { el: Element; parent: Element | null; prev: Element | null } | undefined {
  const look = mainTree(doc)?.look;
  for (let i = doc.has(b.id) ? doc.indexOf(b.id) : -1, made = false; look && i >= 0; i--, made = true) {
    const x = doc.blocks[i];
    if (made && (x.cell !== b.cell || x.note !== b.note || x.endnote !== b.endnote)) continue;
    const el = look.element(x.source?.node);
    if (el) return { el, parent: (x.source!.kind === 'element' || !made ? el.parent : el) as Element | null, prev: made ? el : el.prev as Element | null };
  }
  return undefined;
}
/** A block's element at its place, for text to stand in. `as`: another element in its place. */
export function frameOf(doc: Doc, b: Block, as?: Wrap): Frame | undefined {
  const look = mainTree(doc)?.look, at = placeOf(doc, b);
  if (!look || !at) return undefined;
  const w = as ?? elementOf(b), dresser = new Dresser(look), seat = b.list === undefined ? at.parent : seatOf(look, b, at.parent);
  return w ? dresser.dressBlock(w, as ? undefined : b.format?.base, b.dir, [], seat, at.prev) : dresser.inside(at.el);
}
