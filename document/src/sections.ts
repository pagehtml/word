// Sections: a stretch of the text on pages of their own name, with a number to
// start from, room at its sides, or columns. In a file these are elements around blocks, so a
// change of them is one of the document's tree and not of a block: the document is written,
// the elements are split and put where the stretch starts and ends, and it is read again.
// Every block keeps its id and its text, and takes its place in the new tree.
import { isEndnotes } from './roles';
import { commentsOf } from './review';
import { parse, parseFragment, serializeOuter } from 'parse5';
import { parseDeclarations } from './css';
import { readTree, type HtmlNode } from './html';
import { KEEP, type Block, type Doc, type MultiCol, type SourceTree } from './model';
import type { PageSetup } from './page';
import { putHead, runningNodes } from './heads';
import { inNotes } from './reform';
import { forgetTree, mainTree, writeDoc } from './serialize';
import type { Computed, Element } from './style';
import { rootOf } from './tableparts';

type Node = HtmlNode & { parentNode?: Node | null };

/** Columns, px. `widths`: each column's and the gap after it, in turns. */
export interface ColumnsLook { count: number; gap?: number; widths?: number[]; rule?: { width: number; color: string }; /** A short column is stretched, each space by up to this, px (`MultiCol.stretch`). */ stretch?: number }

/** What a stretch of the text, from one block to another, has from now on. What is not here stays; null: none. */
export interface SectionEdit {
  from: number;
  to: number;
  /** The name of its pages; null: the document's page. */
  page?: string | null;
  /** The side of the page it starts on. */
  side?: 'left' | 'right' | null;
  /** The number of its first page; null: it goes on from the one before. */
  number?: number | null;
  /** Room at its sides beyond the page's margins, px: less than none makes it wider. */
  insets?: { left: number; right: number } | null;
  columns?: ColumnsLook | null;
}

/** A run of blocks on pages of one name, with one room at its sides. */
export interface Section {
  from: number;
  to: number;
  name?: string;
  number?: number;
  side?: 'left' | 'right';
  insets: { left: number; right: number };
}

/** What a document holds beyond its text, to take a change of sections back exactly. */
export interface DocState { tree: SourceTree; blocks: Map<number, Block> }

const KEYS = ['type', 'dir', 'format', 'source', 'cell', 'multicol', 'caption', 'element', 'list', 'anchors'] as const;
const CONTAINER = /^(div|section|article|main)$/;

type Room = Section['insets'];
/** The sections of the text, in order. */
export function sectionsOf(doc: Doc): Section[] { return sectionsIn(doc.blocks, mainTree(doc)?.look).sections; }
/**
 * The sections, and for each element that gives a stretch of one its page and its room, the section's own room. A stretch
 * may stand out of the rest: a table as wide as the paper, and columns after it. The room of a section is what most of its text has.
 */
function sectionsIn(blocks: readonly Block[], look: SourceTree['look']): { sections: Section[]; rooms: Map<Node, Room> } {
  const out: Section[] = [], own = look ? roomsIn(look, blocks) : new Set<Node>(), none: { node?: Node; room: Room } = { room: { left: 0, right: 0 } };
  const memo = new Map<string, typeof none>(), ids = new Map<Node, number>();
  /** The element that names a block's page, or, on the document's page, the element of the section; and the room it adds at its sides. */
  const givenBy = (b: Block): typeof none => {
    const name = b.format?.pageName, at = b.source?.node as Node | null | undefined;
    if (!look || !at) return none;
    // Blocks of one element are in the same ones: only a container can be the one, itself included.
    const top = b.source!.kind === 'range' || !at.parentNode ? at : at.parentNode, key = `${ids.get(top) ?? ids.set(top, ids.size).get(top)}|${name ?? ''}`, itself = b.source!.kind !== 'range' && CONTAINER.test(at.tagName ?? '');
    const find = (n: Node | null | undefined): typeof none => {
      for (; n; n = n.parentNode) {
        const el = look.element(n), c = el && look.computed(el);
        if (c && (name === undefined ? own.has(n) : c.page === name)) return CONTAINER.test(el.tag) ? { node: n, room: { left: c.marginLeft, right: c.marginRight } } : none;
      }
      return none;
    };
    if (itself) return find(at);
    if (at !== top && name !== undefined) { const el = look.element(at), c = el && look.computed(el); if (c && c.page === name) return none; }
    let r = memo.get(key);
    if (!r) memo.set(key, r = find(top));
    return r;
  };
  /** By section: the rooms in it, with how much text each has. */
  const has: { room: Room; text: number; nodes: Set<Node> }[][] = [];
  /** The room most of a section's text has: a few lines at its start with another are no measure of it, and one that is joined to it takes this. */
  const most = (i: number) => has[i].reduce((a, b) => (b.text > a.text ? b : a)).room;
  for (const b of blocks) {
    if (b.note !== undefined) continue;
    const last = out[out.length - 1], name = b.format?.pageName, side = opens(b), { node, room } = givenBy(b);
    if (last && last.name === name && (!side || sameRoom(room, most(has.length - 1)))) last.to = b.id;
    else {
      const n = b.format?.pageNumber;
      out.push({ from: b.id, to: b.id, ...(name !== undefined && { name }), ...(n !== undefined && { number: n }), ...(side && side !== 'page' && { side }), insets: room });
      has.push([]);
    }
    const of = has[has.length - 1], one = of.find((x) => sameRoom(x.room, room)) ?? of[of.push({ room, text: 0, nodes: new Set() }) - 1];
    one.text += b.text.length;
    if (node) one.nodes.add(node);
  }
  const rooms = new Map<Node, Room>();
  out.forEach((s, i) => {
    s.insets = most(i);
    for (const x of has[i]) for (const n of x.nodes) if (!rooms.has(n)) rooms.set(n, s.insets);
  });
  return { sections: out, rooms };
}
/** What a block says of the page it starts, if it starts one. */
const opens = (b: Omit<Block, 'id' | 'version'>) => (b.cell ? rootOf(b.cell).breakBefore : b.multicol?.breakBefore ?? b.format?.breakBefore);
/**
 * The elements of sections on the document's own page: room at their sides, and pages of their own, as what is after them starts a page too.
 * Any other element with room at its sides is a part of the text around it. One section may be a few of them in a row with the same room, as a section that was joined to it is.
 */
function roomsIn(look: NonNullable<SourceTree['look']>, blocks: readonly Omit<Block, 'id' | 'version'>[]): Set<Node> {
  const text = blocks.filter((b) => b.note === undefined), out = new Set<Node>(), rooms = new Map<Node, Room | null>(), none = new Set<Node>();
  const roomOf = (n: Node): Room | null => {
    let r = rooms.get(n);
    if (r === undefined) {
      const el = CONTAINER.test(n.tagName ?? '') ? look.element(n) : undefined, c = el && look.computed(el);
      rooms.set(n, r = c && c.page === 'auto' && (c.marginLeft !== 0 || c.marginRight !== 0) && !c.absolute && c.float === 'none' && (c.columnCount ?? 1) <= 1 ? { left: c.marginLeft, right: c.marginRight } : null);
    }
    return r;
  };
  let open: { room: Room; nodes: Set<Node> }[] = [];
  text.forEach((b, i) => {
    const mine: Node[] = [], starts = i === 0 || !!opens(b);
    if (b.format?.pageName === undefined) for (let n = b.source?.node as Node | null | undefined; n && n.tagName !== 'body'; n = n.parentNode) if (!none.has(n) && roomOf(n)) mine.push(n);
    const go = open.filter((r) => mine.some((n) => r.nodes.has(n))), over = open.filter((r) => !go.includes(r));
    if (starts) for (const r of over) for (const n of r.nodes) out.add(n);
    for (const n of mine) {
      if (go.some((r) => r.nodes.has(n))) continue;
      const room = roomOf(n)!, on = starts ? undefined : over.find((r) => sameRoom(r.room, room));
      // It starts a page, by itself or by the first block in it, or goes on from one that did.
      if (starts) go.push({ room, nodes: new Set([n]) }); else if (on) { on.nodes.add(n); go.push(on); } else none.add(n);
    }
    open = go;
  });
  for (const r of open) for (const n of r.nodes) out.add(n);
  return out;
}
const sameRoom = (a: Room, b: Room) => Math.abs(a.left - b.left) < 0.01 && Math.abs(a.right - b.right) < 0.01;
/** The section a block of the text is in. */
export function sectionAt(doc: Doc, id: number): Section | undefined {
  const at = doc.indexOf(id);
  return sectionsOf(doc).find((s) => doc.indexOf(s.from) <= at && at <= doc.indexOf(s.to));
}
/** The blocks in the columns this one is in, and what the columns are. */
export function columnsAt(doc: Doc, id: number): { from: number; to: number; columns: MultiCol } | undefined {
  const columns = doc.get(id).multicol;
  if (!columns) return undefined;
  const mine = doc.blocks.filter((b) => b.multicol === columns && b.note === undefined);
  return { from: mine[0].id, to: mine[mine.length - 1].id, columns };
}

/** The width of each column in so many px, and the gap after it. */
export function columnRoom(mc: MultiCol, inner: number): { width: number; gap?: number }[] {
  const parts = mc.widths, sum = parts?.reduce((a, b) => a + b, 0) ?? 1;
  return Array.from({ length: mc.count }, (_, k) => ({ width: parts ? (parts[2 * k] / sum) * inner : (inner - mc.gap * (mc.count - 1)) / mc.count, ...(k < mc.count - 1 ? { gap: parts ? (parts[2 * k + 1] / sum) * inner : mc.gap } : {}) }));
}

export function stateOf(doc: Doc): DocState | undefined {
  const tree = mainTree(doc);
  return tree && { tree, blocks: new Map(doc.blocks.map((b) => [b.id, { ...b, runs: b.runs?.map((r) => ({ ...r })), anchors: b.anchors?.map((a) => ({ ...a })) }])) };
}
const touched = (b: Block) => b.version !== (b.source?.version ?? 0);

/** The document as it was: a block there still is takes all but its text. Returns those whose lines may differ. */
export function putState(doc: Doc, state: DocState): number[] {
  const changed: number[] = [];
  for (const b of doc.blocks) {
    const s = state.blocks.get(b.id);
    if (!s) continue;
    const { text } = b, edited = touched(s) || text !== s.text;
    for (const k of KEYS) if (s[k] === undefined) delete b[k]; else Object.assign(b, { [k]: s[k] });
    if (s.anchors) b.anchors = s.anchors.map((a) => ({ ...a }));
    if (s.runs && text === s.text) b.runs = s.runs.map((r) => ({ ...r }));
    b.version++;
    if (!edited && b.source) b.source.version = b.version;
    changed.push(b.id);
  }
  forgetTree(doc, state.tree);
  return changed;
}

/** Change a stretch of the text. Undefined when the file cannot be read back as the same blocks: nothing changed. */
export function changeSection(doc: Doc, e: SectionEdit): { changed: number[]; was: DocState; page?: PageSetup } | undefined {
  const was = stateOf(doc);
  if (!was) return undefined;
  const mine = order(doc.blocks) as Block[], top = ((parse(writeDoc(doc)) as unknown as HtmlNode).childNodes ?? []).find((n) => n.tagName === 'html')! as Node;
  const a = mine.findIndex((b) => b.id === e.from), z = mine.findIndex((b) => b.id === e.to);
  if (a < 0 || z < a || mine[z].note !== undefined) return undefined;
  // The room is told of the element that names the page: the same one says both.
  const name = mine[a].format?.pageName;
  if (e.insets !== undefined && e.page === undefined) e = { ...e, page: name ?? null };
  const steps = [e];
  // Columns stand in the element of their section: where edits left it in pieces, it is one again first.
  if (e.columns && e.page === undefined && name !== undefined) { const s = sectionAt(doc, e.from); if (s && doc.indexOf(e.to) <= doc.indexOf(s.to)) steps.unshift({ from: s.from, to: s.to, page: name, insets: s.insets }); }
  for (const s of steps) {
    const now = readTree(top), at = order(now.blocks), i = (id: number) => at[mine.findIndex((b) => b.id === id)];
    if (at.length !== mine.length) return undefined;
    // Columns go the way their text does, whatever the language of the document.
    const dirs = s.columns ? new Set(mine.slice(a, z + 1).filter((b) => b.note === undefined).map((b) => b.dir)) : undefined;
    new Surgeon(now.tree, now.tree.look ? roomsIn(now.tree.look, now.blocks) : new Set(), sectionsIn(now.blocks as Block[], now.tree.look).rooms).run(i(s.from), i(s.to), s, dirs?.size === 1 ? [...dirs][0] : undefined);
  }

  return reread(doc, was, mine, top);
}

/** Another content for a running head (heads.ts), a new one, or (null) none. */
export interface HeadEdit { head: string; html: string | null }
export function changeHead(doc: Doc, e: HeadEdit): ReturnType<typeof changeSection> {
  const was = stateOf(doc);
  if (!was) return undefined;
  const top = ((parse(writeDoc(doc)) as unknown as HtmlNode).childNodes ?? []).find((n) => n.tagName === 'html')! as Node;
  putHead(top, headsIn(top), e.head, e.html);
  return reread(doc, was, order(doc.blocks) as Block[], top);
}
/**
 * A table of the text that is put on its side, or straight again; `caption`: the paragraph right before it or right
 * after it that is its caption from now on, and turns with it.
 */
export interface SideEdit { table: number; turn: 0 | 90 | 270; caption?: { block: number; side: 'top' | 'bottom' } }
export function changeSide(doc: Doc, e: SideEdit): ReturnType<typeof changeSection> {
  const was = stateOf(doc);
  if (!was) return undefined;
  const mine = order(doc.blocks) as Block[], top = ((parse(writeDoc(doc)) as unknown as HtmlNode).childNodes ?? []).find((n) => n.tagName === 'html')! as Node, at = order(readTree(top).blocks);
  const node = (id: number) => at[mine.findIndex((b) => b.id === id)]?.source;
  let table: Node | undefined;
  for (let n = node(e.table)?.node as Node | null | undefined; n; n = n.parentNode) if (n.tagName === 'table') table = n;
  if (!table || at.length !== mine.length) return undefined;
  declare(table, { 'writing-mode': e.turn ? (e.turn === 90 ? 'sideways-rl' : 'sideways-lr') : null });
  if (e.caption && !kids(table).some((n) => n.tagName === 'caption')) {
    const s = node(e.caption.block), p = s?.node as Node | undefined;
    if (s?.kind !== 'element' || !p || !/^(p|h[1-6]|div)$/.test(p.tagName ?? '')) return undefined;
    const caption: Node = { nodeName: 'caption', tagName: 'caption', attrs: [{ name: 'style', value: `caption-side: ${e.caption.side}` }], childNodes: [], parentNode: table, ...{ namespaceURI: 'http://www.w3.org/1999/xhtml' } };
    const from = kids(p.parentNode!);
    from.splice(from.indexOf(p), 1);
    p.parentNode = caption;
    kids(caption).push(p);
    kids(table).unshift(caption);
    // The two stay together by what a caption is.
    declare(p, { 'break-after': null });
  }
  return reread(doc, was, mine, top);
}
/** The running elements of a tree. */
export const headsIn = (top: HtmlNode): Map<string, Node> => runningNodes(top, readTree(top).tree.look!);

/**
 * The file with its look alone: its styles, its pages and its running heads, and one empty paragraph. That
 * stands in the section the text began in, whose pages may be of a name of their own.
 */
export function emptied(html: string): string {
  const top = ((parse(html) as unknown as HtmlNode).childNodes ?? []).find((n) => n.tagName === 'html')! as Node, heads = new Set(headsIn(top).values());
  const body = (top.childNodes as Node[]).find((n) => n.tagName === 'body')!, has = (n: Node, name: string) => n.attrs?.some((a) => a.name === name);
  const first = (n: Node) => ((n.childNodes ?? []) as Node[]).find((c) => c.tagName && !heads.has(c) && !has(c, 'hidden'));
  let shell = '<p><br></p>';
  const around: Node[] = [];
  for (let n = first(body); n?.tagName === 'section' && !has(n, 'role'); n = first(n)) around.push(n);
  for (const n of around.reverse()) { n.childNodes = parseFragment(shell).childNodes as unknown as Node[]; shell = serializeOuter(n as never); }
  body.childNodes = parseFragment(`\n${[...heads].map((n) => `${serializeOuter(n as never)}\n`).join('')}${shell}\n`).childNodes as unknown as Node[];
  return `<!DOCTYPE html>\n${serializeOuter(top as never)}\n`;
}

const order = (bs: Omit<Block, 'id' | 'version'>[]) => [...bs.filter((b) => b.note === undefined), ...inNotes(bs.filter((b) => b.note !== undefined))];
/** The blocks take their places in the file's tree as it is now. */
function reread(doc: Doc, was: DocState, mine: Block[], top: Node): ReturnType<typeof changeSection> {
  const r = readTree(top), got = order(r.blocks);
  // Comments are not in the history: one map, whichever tree stands.
  r.tree.comments = commentsOf(doc);
  r.tree.made = mainTree(doc)?.made;
  if (got.length !== mine.length) return undefined;
  const changed: number[] = [];
  mine.forEach((b, i) => {
    const x = got[i], format = x.format && { ...x.format, base: doc.style(x.format.base) };
    const other = b.type !== x.type || b.dir !== x.dir || !!b.cell || !!x.cell || !!b.multicol || !!x.multicol || !!b.caption || !!x.caption || JSON.stringify(b.format) !== JSON.stringify(format);
    b.type = x.type; b.dir = x.dir; b.format = format;
    for (const k of ['source', 'cell', 'multicol', 'caption'] as const) if (x[k]) Object.assign(b, { [k]: x[k] }); else delete b[k];
    // Said by the file now.
    delete b.element; delete b.list;
    if (b.anchors) {
      const kept = (x.anchors ?? []).filter((n) => n.id.startsWith(KEEP));
      b.anchors = b.anchors.flatMap((n) => { if (!n.id.startsWith(KEEP)) return [n]; const k = kept.shift(); return k ? [{ ...n, id: k.id }] : []; });
    }
    if (other) { b.version++; changed.push(b.id); }
    if (b.source) b.source.version = b.version;
  });
  forgetTree(doc, r.tree);
  return { changed, was, page: r.page };
}

const styleOf = (n: Node) => parseDeclarations(n.attrs?.find((a) => a.name === 'style')?.value ?? '');
/** Declarations of the element's own `style`: null takes one out. */
function declare(n: Node, props: Record<string, string | null>) {
  const had = styleOf(n), ds = had.flatMap((d) => (props[d.property] === null ? [] : [`${d.property}: ${props[d.property] ?? d.value}${d.important ? ' !important' : ''}`]));
  for (const [k, v] of Object.entries(props)) if (v !== null && !had.some((d) => d.property === k)) ds.push(`${k}: ${v}`);
  const attrs = (n.attrs ?? []).filter((a) => a.name !== 'style');
  n.attrs = ds.length ? [...attrs, { name: 'style', value: ds.join('; ') }] : attrs;
}
const real = (n: Node) => (n.nodeName === '#text' ? /\S/.test(n.value ?? '') : n.nodeName !== '#comment');
const kids = (n: Node) => (n.childNodes ??= []) as Node[];
const isNote = (n: Node) => n.tagName === 'aside';
const num = (x: number) => `${+x.toFixed(5)}px`;
const COLUMNS = ['columns', 'column-count', 'column-gap', 'column-rule', 'column-rule-width', 'column-rule-style', 'column-rule-color', '--pagehtml-column-widths', 'align-content', '--pagehtml-gap-stretch-max'];
const OURS = new Set(['page', 'break-before', 'counter-set', 'margin-left', 'margin-right', ...COLUMNS]);

/** Splits elements around a stretch of blocks, and puts one around it. */
class Surgeon {
  /** A piece split from an element of the file has its look. */
  private from = new Map<Node, Node>();
  private blocks: Set<unknown>;
  constructor(private tree: SourceTree, /** The elements of sections on the document's page. */ private rooms: Set<Node>, /** Each element that gives a stretch its room, with the room of its section. */ private sections: Map<Node, Room>) { this.blocks = new Set(tree.sources.map((s) => s.node)); }

  private el(n: Node): Element | undefined { return this.tree.look!.element(this.from.get(n) ?? n); }
  /** What the stylesheet says of an element, apart from its own `style`. */
  private ruled(n: Node): Computed | undefined {
    const el = this.el(n);
    if (!el) return undefined;
    const { style: _s, ...attrs } = el.attrs, look = this.tree.look!;
    return look.cascade.compute({ ...el, attrs }, el.parent ? look.computed(el.parent as Element) : null);
  }
  private computed(n: Node): Computed | undefined { const el = this.el(n); return el && this.tree.look!.computed(el); }

  /** The children of one element that a block is: its element or its stretch of text, its whole table, its whole item of the outermost list, the whole list of endnotes it is in, the whole box on the page or at the side it is in. */
  private unit(b: Omit<Block, 'id' | 'version'>): [Node, Node] {
    const s = b.source!, n = s.node as Node;
    let lo = n, hi = n;
    if (s.kind === 'range') { lo = kids(n)[s.from!]; hi = kids(n)[Math.max(s.from!, s.to! - 1)]; }
    for (let x: Node | null | undefined = lo; x && x.tagName !== 'body'; x = x.parentNode) {
      if (x.tagName === 'table' || /^[ou]l$/.test(x.parentNode?.tagName ?? '') || isEndnotes(x) || (x.tagName === 'div' && this.box(x))) lo = hi = x;
    }
    return [lo, hi];
  }

  private box(n: Node): boolean { const c = this.computed(n); return !!c && (c.absolute || c.float !== 'none'); }

  run(a: Omit<Block, 'id' | 'version'>, z: Omit<Block, 'id' | 'version'>, e: SectionEdit, dir?: 'ltr' | 'rtl') {
    const [start] = this.unit(a), [, end] = this.unit(z);
    // Notes after the last block are of blocks before them.
    let past = end;
    for (let k = kids(end.parentNode!).indexOf(end) + 1, all = kids(end.parentNode!); k < all.length; k++) { if (isNote(all[k])) past = all[k]; else if (real(all[k])) break; }
    const up = (n: Node) => { const out: Node[] = []; for (let x = n.parentNode; x; x = x.parentNode) { out.push(x); if (x.tagName === 'body') break; } return out; };
    const ways = up(start), others = new Set(up(past));
    // Where both are in, and out of every element that says what this one is about.
    let limit = ways.findIndex((n) => others.has(n));
    ways.forEach((n, i) => {
      const c = this.computed(n);
      if (i < ways.length - 1 && i >= limit && (/^[ou]l$/.test(n.tagName!) || (c?.columnCount ?? 1) > 1 || (e.page !== undefined && c && c.page !== 'auto') || (e.insets !== undefined && this.rooms.has(n)))) limit = i + 1;
    });
    // The section's own element, which holds the stretch and nothing else, is the one to say more.
    if (e.page !== undefined || e.side !== undefined || e.number !== undefined || e.insets !== undefined) while (limit < ways.length - 1 && this.alone(start, ways[limit], true) && this.alone(past, ways[limit], false)) limit++;
    const parent = ways[limit];
    const after = this.cut(past.parentNode!, this.next(past), parent), before = this.cut(start.parentNode!, start, parent);
    const all = kids(parent), i0 = before ? all.indexOf(before) : all.length, i1 = after ? all.indexOf(after) : all.length;
    const inside = all.slice(i0, i1);

    const walk = (ns: Node[], f: (n: Node, opens: boolean) => void, opens = true) => { let first = opens; for (const n of ns) if (n.tagName) { f(n, first); if (!/^(p|h[1-6]|table|aside)$/.test(n.tagName)) walk(kids(n), f, first); if (real(n) && !isNote(n)) first = false; } else if (real(n)) first = false; };
    const one = inside.filter(real), whole = one.length === 1 && CONTAINER.test(one[0].tagName ?? '') && !this.blocks.has(one[0]) && !this.box(one[0]) ? one[0] : undefined;
    walk(inside, (n, opens) => {
      if (n === whole) return;
      const c = this.ruled(n);
      if (e.page !== undefined) declare(n, { page: c && c.page !== 'auto' ? 'auto' : null });
      if (e.columns !== undefined) declare(n, { ...Object.fromEntries(COLUMNS.map((k) => [k, null])), ...((c?.columnCount ?? 1) > 1 ? { columns: 'auto' } : {}) });
      // The room an element of a section adds goes with it: this one's is all there is. A stretch that stands out of the rest of its section still does, by as much.
      if (e.insets !== undefined && CONTAINER.test(n.tagName!) && !this.blocks.has(n)) {
        const of = this.sections.get(this.from.get(n) ?? n), now = this.computed(n);
        if (of && now) for (const [side, m, was, rule] of [['margin-left', now.marginLeft, of.left, c?.marginLeft], ['margin-right', now.marginRight, of.right, c?.marginRight]] as const) { const left = Math.abs(m - was) < 0.01 ? 0 : m - was; declare(n, { [side]: Math.abs(left - (rule ?? 0)) < 0.01 ? null : left ? num(left) : '0' }); }
        // One an edit made that is in no section's element by now is of a section too.
        else if (now?.page !== 'auto' || (this.edited(n) && !this.within(n))) declare(n, { 'margin-left': c?.marginLeft ? '0' : null, 'margin-right': c?.marginRight ? '0' : null });
      }
      if (opens && e.number !== undefined) this.unnumbered(n);
      // A page break of the paragraph itself stays its own; one for a side is the section's.
      if (opens && e.side !== undefined && /^(left|right|recto|verso)$/.test(this.computed(n)?.breakBefore ?? '')) declare(n, { 'break-before': /^(left|right|recto|verso)$/.test(c?.breakBefore ?? '') ? 'auto' : null });
    });

    const props: Record<string, string | null> = {};
    const rule = whole && this.ruled(whole);
    if (e.page !== undefined) props.page = e.page === null ? (rule && rule.page !== 'auto' ? 'auto' : null) : rule?.page === e.page ? null : e.page;
    if (e.side) props['break-before'] = e.side;
    else if (e.side === null && whole && /^(left|right|recto|verso)$/.test(this.computed(whole)?.breakBefore ?? '')) props['break-before'] = /^(left|right|recto|verso)$/.test(rule?.breakBefore ?? '') ? 'auto' : null;
    if (e.number !== undefined && whole) this.unnumbered(whole);
    if (e.number != null) props['counter-set'] = `page ${e.number}`;
    if (e.columns === null && whole) Object.assign(props, Object.fromEntries(COLUMNS.map((k) => [k, null])), (rule?.columnCount ?? 1) > 1 ? { columns: 'auto' } : {});
    if (e.columns) {
      const { count, gap, widths, rule, stretch } = e.columns;
      Object.assign(props, Object.fromEntries(COLUMNS.map((k) => [k, null])));
      props.columns = String(count);
      if (dir && dir !== this.computed(whole ?? parent)?.direction) {
        props.direction = dir;
        // What has no direction of its own keeps the one it had.
        for (const n of whole ? kids(whole) : inside) { const was = n.tagName && !n.attrs?.some((a) => a.name === 'dir') && this.computed(n)?.direction; if (was && was !== dir) declare(n, { direction: was }); }
      }
      if (gap !== undefined) props['column-gap'] = num(gap);
      // What its class says of the columns it had is not said of these.
      const had = whole && this.ruled(whole);
      if (widths) props['--pagehtml-column-widths'] = widths.map(num).join(' ');
      else if (had?.columnWidths) props['--pagehtml-column-widths'] = 'none';
      if (!rule && had && had.columnRule.style !== 'none') props['column-rule'] = 'none';
      if (stretch !== undefined) { props['align-content'] = 'space-between'; props['--pagehtml-gap-stretch-max'] = Number.isFinite(stretch) ? num(stretch) : 'none'; }
      else if (had?.alignContent === 'space-between') props['align-content'] = 'normal';
      if (rule) props['column-rule'] = `${num(rule.width)} solid ${rule.color}`;
    }
    if (e.insets !== undefined && (e.insets || whole)) for (const side of ['left', 'right'] as const) { const m = e.insets?.[side] ?? 0; props[`margin-${side}`] = Math.abs(m - (rule?.[side === 'left' ? 'marginLeft' : 'marginRight'] ?? 0)) < 0.01 ? null : num(m); }
    if (whole) declare(whole, props);
    else if (Object.values(props).some((v) => v !== null)) {
      const div = { nodeName: 'div', tagName: 'div', attrs: [], namespaceURI: 'http://www.w3.org/1999/xhtml', childNodes: inside, parentNode: parent } as unknown as Node;
      declare(div, props);
      for (const n of inside) n.parentNode = div;
      parent.childNodes = [...all.slice(0, i0), div, ...all.slice(i1)];
    }
    this.tidy(ways[ways.length - 1]);
  }

  /** Nothing before it (or after it) in an element around it. */
  private alone(n: Node, around: Node, before: boolean): boolean {
    for (; n !== around; n = n.parentNode!) { const all = kids(n.parentNode!), i = all.indexOf(n); if ((before ? all.slice(0, i) : all.slice(i + 1)).some(real)) return false; }
    return true;
  }
  private next(n: Node): Node | null { const all = kids(n.parentNode!); return all[all.indexOf(n) + 1] ?? null; }

  /** The place before `x` (null: at the end) in `p`, as one in `limit`: what is around it is split in two. */
  private cut(p: Node, x: Node | null, limit: Node): Node | null {
    for (; p !== limit; p = p.parentNode!) {
      const all = kids(p), i = x ? all.indexOf(x) : all.length;
      if (!all.slice(i).some(real)) { x = this.next(p); continue; }
      if (!all.slice(0, i).some(real)) { x = p; continue; }
      const piece = { ...p, attrs: (p.attrs ?? []).filter((a) => a.name !== 'id').map((a) => ({ ...a })), childNodes: all.slice(i) } as Node;
      this.from.set(piece, this.from.get(p) ?? p);
      for (const n of piece.childNodes as Node[]) n.parentNode = piece;
      p.childNodes = all.slice(0, i);
      if (p.tagName === 'ol') {
        let n = +(p.attrs?.find((a) => a.name === 'start')?.value ?? 1);
        for (const li of kids(p)) if (li.tagName === 'li') n = +(li.attrs?.find((a) => a.name === 'value')?.value ?? n) + 1;
        piece.attrs = [...piece.attrs!.filter((a) => a.name !== 'start'), { name: 'start', value: String(n) }];
      }
      // It goes on: it starts no page, and no number.
      const c = this.computed(piece);
      if (c && !/^(auto|avoid)/.test(c.breakBefore)) declare(piece, { 'break-before': 'auto' });
      this.unnumbered(piece);
      const around = kids(p.parentNode!);
      around.splice(around.indexOf(p) + 1, 0, piece);
      x = piece;
    }
    return x;
  }

  /** No number of a page. Other counters it sets stay. */
  private unnumbered(n: Node) {
    const sets = this.computed(n)?.counterSet ?? [];
    if (sets.some((s) => s.name === 'page')) declare(n, { 'counter-set': sets.filter((s) => s.name !== 'page').map((s) => `${s.name} ${s.n}`).join(' ') || 'none' });
    if (!this.ruled(n)?.counterSet.length && styleOf(n).some((d) => d.property === 'counter-set' && d.value === 'none')) declare(n, { 'counter-set': null });
  }

  /** In the element that gives its section the room. */
  private within(n: Node): boolean { for (let p = n.parentNode; p; p = p.parentNode) if (this.sections.has(this.from.get(p) ?? p)) return true; return false; }

  /** Elements an edit put around a stretch that say nothing any more go. */
  private tidy(n: Node) {
    for (const c of [...kids(n)]) if (c.tagName && !/^(p|h[1-6]|table|aside|ul|ol)$/.test(c.tagName)) this.tidy(c);
    n.childNodes = kids(n).flatMap((c) => {
      if (c.tagName !== 'div' || this.blocks.has(c)) return [c];
      const ds = styleOf(c);
      if ((c.attrs ?? []).some((a) => a.name !== 'style') || ds.length || !this.edited(c)) return [c];
      for (const k of kids(c)) k.parentNode = n;
      return kids(c);
    });
  }
  /** It had a `style` of an edit's. */
  private edited(n: Node): boolean { const s = this.el(n)?.attrs.style; return !!s && parseDeclarations(s).every((d) => OURS.has(d.property)); }
}
