// Writing a Doc as a file. The file it was read from is kept as a tree (the
// blocks' sources), and writing walks that tree: what no block came from (the head, the
// stylesheet, comments, elements outside the format) is written as it was read; a block
// that did not change is written as it was; a block that changed gets its element with its
// attributes, and new inline content from its text and runs. Blocks made by an edit (a
// split, Enter, a paste) follow the block before them, as a copy of their source element
// without its id. Blocks whose source no block claims any more were removed.
//
// A run goes back into the inline elements it was read from, with only what differs from the
// look they give it at its place (dress.ts), so that reading the file again gives the same
// style and the text still follows the stylesheet. What the model does not hold inside a block (an image, a hidden element) stands
// at its place by an anchor (KEEP) and is written back there.
import { BLOCK_ID } from './blockid';
import { ENDNOTES_CLOSE, ENDNOTES_OPEN, isEndList, isEndnote, isReviewRegion } from './roles';
import { boxesIn, isBox, refWrap } from './fields';
import { commentPlaces, commentsHtml } from './review';
import { parse, serializeOuter } from 'parse5';
import { formerElement } from './was';
import { withOwn } from './blockid';
import { mathHtml } from './math';
import { PROFILE_VERSION, readTree, type HtmlNode } from './html';
import { asWritten } from './theme';
import { Dresser, inlineCss, readingCss, type Frame, type Look } from './dress';
import { KEEP, POINT, noteOf, type ListMark, type Block, type BlockSource, type Caption, type CellPos, type Doc, type InlineStyle, type SourceTree, type TablePos, type Wrap } from './model';
import { IN, END, KIND, KIND_END, kindOf, OUT, withLists } from './lists';
import { BASE_CSS, type Element } from './style';
import { partOf, partsOf, rootOf, textCells, writtenTables } from './tableparts';

export { inlineCss };

type Node = HtmlNode & { attrs?: { name: string; value: string; prefix?: string }[]; name?: string };

const VOID = new Set(['area', 'base', 'br', 'col', 'embed', 'hr', 'img', 'input', 'link', 'meta', 'source', 'track', 'wbr', 'param', 'keygen']);
/** Elements that hold text and cannot stand twice: more paragraphs in one are divs inside it. */
const HOLDER = new Set(['aside', 'td', 'th', 'caption', 'body']);
const holds = (n: Node) => HOLDER.has(n.tagName!) || isEndnote(n);

const escText = (s: string) => s.replace(/&/g, '&amp;').replace(/\u00a0/g, '&nbsp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const escAttr = (s: string) => s.replace(/&/g, '&amp;').replace(/\u00a0/g, '&nbsp;').replace(/"/g, '&quot;');
const outer = (n: unknown) => serializeOuter(n as never);

const openTag = (w: Wrap) => `<${w.tag}${w.attrs.map((a) => ` ${a.prefix ? `${a.prefix}:` : ''}${a.name}="${escAttr(a.value)}"`).join('')}>`;
const wrapOf = (n: Node, dropId = false): Wrap => ({ tag: n.tagName!, attrs: (n.attrs ?? []).filter((a) => !(dropId && a.name === 'id')) });
export const startTag = (n: Node): string => openTag(wrapOf(n));
const endTag = (n: Node) => (VOID.has(n.tagName ?? '') ? '' : `</${n.tagName}>`);


export interface WriteOptions {
  /** Only these blocks, in order, with the elements around them and nothing else of the file (reform.ts). The first has a place of its own in the file. */
  only?: Block[];
  /** With `only`: the head too. */
  head?: boolean;
  /** Elements to write some blocks in, by id, though their text is held against the element they have now. */
  as?: Map<number, Wrap>;
  /** Lists of some blocks from now on, by id (Block.list). */
  lists?: Map<number, ListMark | null | undefined>;
  /** Every space as SPACE, so none collapses when the text is read again. */
  exact?: boolean;
}
/** A space that does not collapse, in what is written to be read again at once. */
export const SPACE = '\ue0a0';

/** The element a block is written in: the one it was given, or the one it was read from. Undefined: its text has none of its own. */
export function elementOf(b: Block): Wrap | undefined {
  if (b.element) return b.element;
  const n = b.source?.node as Node | undefined;
  if (!n?.tagName || b.source!.kind !== 'element' || holds(n)) return undefined;
  const w = withOwn(wrapOf(n, true), undefined);
  // An item's own number is that item's alone.
  return b.source!.copy && w.tag === 'li' ? { ...w, attrs: w.attrs.filter((a) => a.name !== 'value') } : w;
}

const isList = (el: Element | null | undefined) => !!el && /^[ou]l$/.test(el.tag) && !isEndList(el);
/** The list an element of the file is in, not past a cell or a note. */
const listAt = (el: Element | null | undefined): Element | null => { for (; el && !/^(td|th|aside|body)$/.test(el.tag) && !isEndnote(el); el = el.parent as Element | null) if (isList(el)) return el; return null; };
const kindIn = (look: Look, el: Element): ListMark => { const c = look.computed(el); return { tag: el.tag as 'ol', type: c.listStyleType, dir: c.direction }; };
/** The kind of the innermost list around a node of the file. */
export function listAround(look: Look, node: unknown): ListMark | null { const el = listAt(look.element(node)); return el && kindIn(look, el); }
/** Where a paragraph stands: out of the file's lists when an edit took it out, or in one an edit made. */
export function seatOf(look: Look, b: Pick<Block, 'list'>, parent: Element | null): Element | null {
  const l = b.list;
  if (l === undefined) return parent;
  for (let el = listAt(parent); el; el = listAt(parent)) parent = el.parent as Element | null;
  const d = new Dresser(look);
  return l ? d.element({ tag: 'li', attrs: l.li ?? [] }, d.element({ tag: l.tag, attrs: [{ name: 'dir', value: l.dir }] }, parent, null), null) : parent;
}

/** How much of a block is the number its file does not write: of a `float: footnote` note, which the reader puts there. */
export const numberLength = (b: Block): number => (b.source?.kind === 'float' && !b.source.copy ? /^\d+\. /.exec(b.text)?.[0].length ?? 0 : 0);

/** Ids of the notes an edit made, or put at another place: none of their blocks stands where the file has a note. */
export function madeNotes(doc: Doc): Set<string> {
  const out = new Set<string>(), read = new Set<string>(), tree = mainTree(doc);
  // One that stood in a cell that is written anew has no place there.
  const w = writtenTables(doc, tree);
  const lost = (n: Node | null | undefined): boolean => { for (; w.tables.size && n; n = n.parentNode as Node | null) { if (w.cells.has(n) || n.tagName === 'caption') return false; if (w.tables.has(n)) return true; } return false; };
  for (const b of doc.blocks) { const id = noteOf(b); if (id !== undefined) (b.source?.kind === 'float' || (b.source && b.source.tree === tree && !b.source.copy && !lost(b.source.node as Node)) ? read : out).add(id); }
  for (const n of read) out.delete(n);
  return out;
}

/** Write a document read from a file (or made in the editor) as a file. */
export function writeDoc(doc: Doc, o: WriteOptions = {}): string {
  const tree = mainTree(doc);
  if (!tree?.look) return freshFile(doc);
  const look = tree.look, dresser = new Dresser(look);
  // Which block each source is now, and the blocks that follow a source without one of their own.
  // A block without a place of its own goes after the last block before it in the same text:
  // the flow, or its note. One that comes before every block of its text goes before the first.
  const primary = new Map<BlockSource, Block>();
  const after = new Map<BlockSource | null, Block[]>();
  const before = new Map<BlockSource, Block[]>();
  const notes = new Map<string, Block>();
  // By text: a note's id, a cell, or undefined for the body.
  type Text = string | CellPos | Caption | undefined;
  const last = new Map<Text, BlockSource>();
  const waiting = new Map<Text, Block[]>();
  // Notes an edit made: each is written whole, after the block it follows in the document.
  const made = madeNotes(doc), group = new Map<Block, Block[]>(), first = new Map<string, Block[]>();
  const blocks = o.only ?? doc.blocks;
  // Tables an edit made or changed: each is written from its elements, where the
  // file has it, or after the block it follows. A cell whose content still stands in the file
  // is written from there; the others hold `items`. `seats`: the place of a table of the file,
  // for what comes before and after it.
  const tables = writtenTables(doc, tree), items = new Map<CellPos, (Block | TablePos)[]>(), seats = new Map<unknown, BlockSource>(), whole = new Map<BlockSource, TablePos>(), newTable = new Map<Block, TablePos>();
  const seen = new Set<TablePos>();
  const seatFor = (t: TablePos): BlockSource | undefined => {
    const n = partsOf(t)?.node;
    return n ? seats.get(n) ?? seats.set(n, { kind: 'element', tree, node: n }).get(n)! : undefined;
  };
  // An endnote is in the flow, and its text is one of its own: what follows it in the flow goes after its element.
  const inEnd = (b: Block): string | undefined => (b.endnote === undefined ? undefined : `\u0000${b.endnote}`);
  const endSeat = (s: BlockSource): BlockSource | undefined => {
    let n = s.node as Node | null | undefined;
    while (n && !isEndnote(n)) n = n.parentNode as Node | null;
    return n ? seats.get(n) ?? seats.set(n, { kind: 'element', tree, node: n }).get(n)! : undefined;
  };
  /** What waited for a place in this text goes before this one. */
  const place = (text: Text, s: BlockSource) => { last.set(text, s); const w = waiting.get(text); if (w) { before.set(s, w); waiting.delete(text); } };
  // One that is not in the columns of the block before it (or is, after one that is not) does not
  // go on inside their element: it goes before the next that has a place. A note stands anywhere.
  let columns: Block['multicol'];
  const parted = (text: Text, b: Block) => text === undefined && last.has(text) && (waiting.has(text) || (b.note === undefined && b.multicol !== columns));
  const follow = (text: Text, b: Block) => { const l = parted(text, b) ? undefined : last.get(text); if (l) (after.get(l) ?? after.set(l, []).get(l)!).push(b); else (waiting.get(text) ?? waiting.set(text, []).get(text)!).push(b); };
  const anew = (c: CellPos | undefined): c is CellPos => !!c && tables.roots.has(rootOf(c)) && !tables.placed.has(c);
  const inCell = (c: CellPos, x: Block | TablePos) => (items.get(c) ?? items.set(c, []).get(c)!).push(x);
  /** A table the text comes to: it has its place, or follows what is before it. */
  const reach = (b: Block) => {
    const way: TablePos[] = [];
    for (let c = b.cell; c; c = c.table.parent) if (!seen.has(c.table)) way.unshift(c.table);
    for (const t of way) {
      seen.add(t);
      if (anew(t.parent)) { inCell(t.parent, t); continue; }
      const seat = seatFor(t), made = tables.roots.has(t.parent ? rootOf(t.parent) : t);
      if (seat && !whole.has(seat)) { if (made) whole.set(seat, t); place(t.parent ?? inEnd(b), seat); if (!t.parent) columns = b.multicol; } else if (made) { newTable.set(b, t); follow(t.parent ?? inEnd(b), b); }
    }
  };
  // A caption with a place in the file: what an edit adds to it stays in it, and what follows its table follows the table.
  const captions = new Set(blocks.flatMap((b) => (b.caption && b.note === undefined && b.source?.tree === tree && !b.source.copy ? [b.caption] : [])));
  const known = (b: Block) => { const id = noteOf(b); if (id !== undefined && !notes.has(id)) notes.set(id, b); };
  if (o.only) doc.blocks.forEach(known);
  // The first item of a list may be gone while a piece split off it is still there: the piece takes its place, and with it
  // the list, or it would have a list of its own before that one. Only where nothing of the file stands between them.
  const heirs = new Map<Block, BlockSource>();
  const row = doc.blocks.filter((b) => b.note === undefined && b.endnote === undefined);
  if (row.some((b) => b.source?.copy && (b.source.node as Node).tagName === 'li')) {
    const order = new Map(tree.sources.map((s, i) => [s, i])), first1 = new Map<unknown, BlockSource>(), own1 = (b: Block) => (b.source && b.source.tree === tree && !b.source.copy ? order.get(b.source) : undefined);
    for (const s of tree.sources) if (s.kind === 'element' && !first1.has(s.node)) first1.set(s.node, s);
    const held = new Set(doc.blocks.map((b) => (own1(b) !== undefined ? b.source! : undefined))), after1: number[] = [];
    for (let i = row.length - 1, next = Infinity; i >= 0; i--) { after1[i] = next; next = own1(row[i]) ?? next; }
    let last1 = -1;
    row.forEach((b, i) => {
      last1 = own1(b) ?? last1;
      const s = b.source?.copy && b.source.tree === tree && b.source.kind === 'element' && (b.source.node as Node).tagName === 'li' && b.list === undefined ? first1.get(b.source.node) : undefined, at = s && order.get(s)!;
      if (!s || held.has(s) || at! <= last1 || at! >= after1[i]) return;
      heirs.set(b, s);
      held.add(s);
      last1 = at!;
    });
  }
  let lastFlow: Block | undefined;
  for (const b of blocks) {
    known(b);
    if (b.note === undefined) { lastFlow = b; if (b.cell) reach(b); }
    const heir = heirs.get(b), s = heir ?? b.source, text: Text = b.note ?? b.cell ?? (b.caption && captions.has(b.caption) ? b.caption : inEnd(b)), own = noteOf(b);
    if (b.note === undefined && anew(b.cell)) { inCell(b.cell, b); continue; }
    if (s && s.tree === tree && !s.copy && !primary.has(s) && !(own !== undefined && made.has(own))) {
      primary.set(s, b);
      // Its element first: what waited in the flow goes before all of it.
      const seat = b.endnote !== undefined ? endSeat(s) : undefined;
      if (seat && last.get(undefined) !== seat) { place(undefined, seat); columns = b.multicol; }
      place(text, s);
      if (text === undefined) columns = b.multicol;
      continue;
    }
    if (own !== undefined && made.has(own)) {
      const has = first.get(own);
      if (has) { has.push(b); continue; }
      const all = [b];
      first.set(own, all);
      group.set(b, all);
      // A note stands in the cell it is called from.
      if (b.endnote !== undefined) follow(undefined, b); else if (anew(lastFlow?.cell)) inCell(lastFlow.cell, b); else follow(lastFlow?.cell, b);
      continue;
    }
    follow(text, b);
  }
  // A flow block before every other goes first in the body; a note's with no block left, nowhere it could be read as one.
  const rest = waiting.get(undefined) ?? [], end = last.get(undefined);
  if (end) after.set(end, [...(after.get(end) ?? []), ...rest]);
  after.set(null, end ? [] : rest);
  // The nodes on the way to a source, and the sources by node.
  const onPath = new Set<unknown>();
  const byNode = new Map<unknown, BlockSource[]>();
  const sources = o.only ? [...primary.keys()] : tree.sources;
  for (const s of sources) {
    (byNode.get(s.node) ?? byNode.set(s.node, []).get(s.node)!).push(s);
    for (let n = s.node as Node | null | undefined; n && !onPath.has(n); n = n.parentNode as Node | null) onPath.add(n);
  }
  for (const n0 of seats.keys()) for (let n = n0 as Node | null | undefined; n && !onPath.has(n); n = n.parentNode as Node | null) onPath.add(n);
  const root = tree.root as Node;
  const htmlNode = root.nodeName === '#document' ? (root.childNodes ?? []).find((c) => c.tagName === 'html') : root;
  const bodyNode = (htmlNode?.childNodes ?? []).find((c) => c.tagName === 'body');
  // Blocks of an edit alone, in a document with no other left of the file: they are written in its body.
  if (o.only && after.get(null)?.length) for (let n = bodyNode as Node | null | undefined; n && !onPath.has(n); n = n.parentNode as Node | null) onPath.add(n);
  const texts = tables.roots.size ? textCells(tree.sources) : undefined;
  // Notes of the file that had blocks when it was read.
  const asides = new Set<unknown>();
  if (!o.only) for (const s of tree.sources) for (let n = s.node as Node | null | undefined; n; n = n.parentNode as Node | null) if (n.tagName === 'aside') { asides.add(n); break; }
  // Those with a block of the document in them now.
  const live = new Set<unknown>();
  /** Tables with nothing left but their caption. */
  const bare = new Map<unknown, Node>(), waits: Node[] = [];
  const lives = (n: Node | null | undefined, on = false) => { for (; n && !live.has(n); n = n.parentNode as Node | null) { live.add(n); if (n.tagName === 'caption' && !on) { waits.push(n); return; } } };
  for (const s of [...primary.keys(), ...whole.keys()]) lives(s.node as Node);
  for (const c of waits) { const t = c.parentNode as Node | null | undefined; if (t && !live.has(t) && !o.only) bare.set(t, c); lives(t, true); }
  // A block that is the one read, with the text it had: written as it was. A split piece that
  // is first now, or a block whose text went and came back through edits, is written anew.
  // An editor holds the empty paragraph a file writes as <br> with no text at all.
  const changed = (b: Block) => heirs.has(b) || (!!tree.made?.size && !!b.anchors?.some((a) => tree.made!.has(a.id))) || b.version !== (b.source?.version ?? 0) || (b.text !== b.source?.text && !(b.text === '' && b.source?.text === '\n'));
  const idOf = (n: Node) => n.attrs?.find((a) => a.name === 'id')?.value;
  // Ids on elements that stay where they are, around blocks: an anchor at one is written by
  // that element. Every other anchor of a block written anew is an empty span at its place.
  // Ids whose element is not written any more: of a block that went or is written anew (its
  // inline elements), and the block element's own when it does not keep it. They go as spans.
  const released = new Set<string>();
  const keepsId = (s: BlockSource, b: Block) => { const id = idOf(s.node as Node); return id !== undefined && s.kind === 'element' && !!b.anchors?.some((a) => a.id === id && a.offset === 0); };
  for (const s of sources) {
    const b = primary.get(s);
    if (b && !changed(b)) continue;
    for (const id of s.ids ?? []) released.add(id);
    const own = s.kind !== 'range' ? idOf(s.node as Node) : undefined;
    if (own !== undefined && !(b && keepsId(s, b))) released.add(own);
  }

  const edited = primary.size !== tree.sources.length || doc.blocks.length !== primary.size || doc.blocks.some(changed);
  // Lists an edit made or left: between signs, which become lists at the end (lists.ts).
  const kindAt = (el: Element) => kindIn(look, el);
  const listFor = (b: Block): ListMark | null | undefined => (o.lists?.has(b.id) ? o.lists.get(b.id) : b.list);
  const seat = (b: Block, parent: Element | null, l = b.list) => seatOf(look, { list: l }, parent);
  const inList = (html: string, l: ListMark | null | undefined) => (l === undefined ? html : l === null ? OUT + html + IN : `${OUT}${KIND}${kindOf(l)}${KIND_END}${openTag({ tag: 'li', attrs: l.li ?? [] })}${html}</li>${END}${IN}`);
  const listed = (b: Block, html: string) => inList(html, listFor(b));

  /** The last element written in each parent: what `h2 + p` and `:first-child` see. */
  const lastIn = new Map<unknown, Element | null>();
  const prevIn = (p: Element | null | undefined) => (p && lastIn.get(p)) || null;
  /** The paragraph an element of the file speaks for, with its lasting id: the text straight in it. */
  const idIn = (n: Node): Block | undefined => {
    const all = n.tagName === 'body' ? undefined : byNode.get(n), own = all?.find((s) => s.kind === 'element') ?? all?.find((s) => s.kind === 'range' && primary.has(s));
    const b = own && primary.get(own);
    return !b || (own.kind === 'range' && (b.element || o.as?.has(b.id) || listFor(b) !== undefined)) ? undefined : b;
  };
  const start = (n: Node) => (byNode.has(n) ? openTag(withOwn(wrapOf(n), idIn(n))) : startTag(n));
  const stylesOf = (b: Block) => (b.runs ?? []).filter((r) => r.end > r.start && !r.image && b.text.slice(r.start, r.end) !== '\n').map((r) => r.style);

  /** A block's inline content, from its text, runs and anchors, in the element `frame`. */
  const inline = (b: Block, frame: Frame, tagId?: string): string => {
    const text = b.text;
    const at = new Map<number, string[]>();
    for (const a of b.anchors ?? []) {
      let html: string | undefined;
      if (a.id.startsWith(KEEP)) html = outer(tree.keeps[+a.id.slice(KEEP.length)]);
      else if (a.id.startsWith(POINT)) html = tree.comments?.has(a.id.slice(POINT.length)) === false ? undefined : `<span aria-details="${escAttr(a.id.slice(POINT.length))}"></span>`;
      else if (a.id !== tagId && (released.has(a.id) || tree.made?.has(a.id))) html = `<span id="${escAttr(a.id)}"></span>`;
      if (html !== undefined) (at.get(a.offset) ?? at.set(a.offset, []).get(a.offset)!).push(html);
    }
    const base = b.format?.base;
    const runs = b.runs?.length ? b.runs : [{ start: 0, end: text.length, style: base! }];
    let out = '';
    let open: Frame[] = [frame];
    const top = () => open[open.length - 1];
    // The reading of a `ruby` closes it: it looks as the first letter under it.
    let now: InlineStyle | undefined, under: InlineStyle | undefined;
    const reading = (f: Frame) => { const css = under ? readingCss(under, f.c) : ''; return `<rt${css ? ` style="${escAttr(css)}"` : ''}>${escText(f.wrap.reading!.text)}</rt>`; };
    const go = (to: Frame[]) => {
      let k = 0;
      while (k < open.length && open[k] === to[k]) k++;
      for (let i = open.length - 1; i >= k; i--) out += `${open[i].wrap.reading ? reading(open[i]) : ''}</${open[i].wrap.tag}>`;
      for (let i = k; i < to.length; i++) { if (to[i].wrap.reading) under = now; out += openTag(to[i].wrap); to[i - 1].last = to[i].el; }
      open = to;
    };
    const put = (html: string, tag: string) => { out += html; top().last = dresser.element({ tag, attrs: [] }, top().el, top().last); };
    // A tab stays one inside `white-space: pre` alone, in the class the file has for it.
    const tab = () => { if (top().c.whiteSpace === 'pre') out += '&#9;'; else put(tree.tabClass !== undefined ? `<span class="${escAttr(tree.tabClass)}">&#9;</span>` : '<span style="white-space: pre">&#9;</span>', 'span'); };
    const held = (i: number) => { for (const h of at.get(i) ?? []) put(h, /^<([a-z][\w-]*)/i.exec(h)?.[1].toLowerCase() ?? 'span'); };
    for (const r of runs) {
      if (r.end <= r.start) continue;
      const s = r.style;
      let boxes: { to: Frame[]; before: Frame[]; at: Set<number> } | undefined;
      now = s;
      const mine = (w: Wrap) => {
        if (w.ref) return r.ref !== undefined && (r.ref.target && r.ref.what !== 'count' && r.ref.what !== 'string' ? w.attrs.some((a) => a.name === 'href' && a.value === `#${r.ref!.target}`) : w.tag !== 'a');
        if (w.tag !== 'a') return true;
        const to = w.attrs.find((a) => a.name === 'href')?.value;
        // A note's call is a link of its own; any other link is the text's.
        return !to?.startsWith('#') || !notes.has(to.slice(1)) || r.note === to.slice(1) || r.image !== undefined;
      };
      if (r.image) {
        // The image as the file had it; one made in the editor, from its size.
        const n = (r.image as { node?: Node }).node;
        const w = typeof r.image.width === 'number' ? `width: ${r.image.width}px` : r.image.width ? `width: ${r.image.width.pct}%` : '';
        const h = r.image.height !== null ? `height: ${r.image.height}px` : '';
        go([frame, ...around(frame, open, (s?.wrap ?? []).filter(mine))]);
        held(r.start);
        if (r.image.math) { put(n ? outer(n) : mathHtml(r.image.math), 'math'); continue; }
        put(r.image.attrs ? openTag({ tag: 'img', attrs: r.image.attrs }) : n ? outer(n) : `<img src="${escAttr(r.image.src)}"${w || h ? ` style="${[w, h].filter(Boolean).join('; ')}"` : ''}>`, 'img');
        continue;
      }
      const float = r.note !== undefined ? notes.get(r.note) : undefined;
      if (float?.source?.kind === 'float') {
        go([frame, ...around(frame, open, (s?.wrap ?? []).filter(mine))]);
        put(floatHtml(float), 'span');
        continue;
      }
      const call: Wrap | undefined = r.note !== undefined ? { tag: 'a', attrs: [{ name: 'role', value: 'doc-noteref' }, { name: 'href', value: `#${r.note}` }] }
        : r.ref ? refWrap(r.ref) : undefined;
      if (s ?? base) {
        const to = dresser.frames(open, s ?? base!, mine, call), field = r.ref && at.has(r.start) ? to.findIndex((f) => f.wrap.ref) : -1;
        // What points at the place of a field stands before it: the text of a field is written anew.
        if (field > 0) { go(to.slice(0, field)); held(r.start); at.delete(r.start); }
        // Each box is an element of its own, also right after another.
        const box = to.findIndex((f) => isBox(f.wrap));
        if (box > 0) { boxes = { to, before: to.slice(0, box), at: new Set(boxesIn(text, r).map((x) => x.start)) }; if (open.includes(to[box])) go(boxes.before); }
        go(to);
      }
      for (let i = r.start; i < r.end; i++) {
        if (boxes && i > r.start && boxes.at.has(i)) { go(boxes.before); go(boxes.to); }
        held(i);
        if (text[i] === '\n') put('<br>', 'br'); else if (text[i] === '\t') tab(); else out += o.exact && text[i] === ' ' ? SPACE : escText(text[i]);
      }
    }
    go([frame]);
    held(text.length);
    return out + (b.end?.space && !text.endsWith(' ') ? ' ' : '') + emptyLine(text);
  };

  /** The elements around an image or a note, as they were: they give text a look, and there is none here. */
  const around = (frame: Frame, open: Frame[], wraps: Wrap[]): Frame[] => dresser.plain(frame, open, wraps);

  /** A `float: footnote` element: as it was, or anew from its note without the number the reader put before it. */
  const floatHtml = (b: Block): string => {
    const n = b.source!.node as Node;
    if (!changed(b)) return outer(n);
    const cut = numberLength(b);
    const rest: Block = { ...b, text: b.text.slice(cut), runs: b.runs?.map((r) => ({ ...r, start: Math.max(0, r.start - cut), end: r.end - cut })).filter((r) => r.end > 0), anchors: b.anchors?.map((a) => ({ ...a, offset: Math.max(0, a.offset - cut) })) };
    const el = look.element(n)!;
    const f = dresser.block(wrapOf(n), el.parent as Element, el.prev as Element | null, false);
    return startTag(n) + inline(rest, f) + endTag(n);
  };

  /** A block that has no source of its own here: a copy of its source element, or an element of its type. */
  const extra = (b: Block, inRange: boolean, parent: Element | null): string => {
    const n = b.source?.node as Node | undefined;
    // Its place is not the one its look came from, and the element says what the place does not
    // give: the block's text style, its direction (Enter after a heading takes the heading's)
    // and its language (it may have come from a div around the paragraph).
    // Text of an anonymous block, or inside its parent: a block element of the same type would
    // end that parent (an li in an li), and one of its type would be a list item. A div.
    const own = !inRange && !b.element && elementOf(b);
    const w: Wrap = own || (b.element && (inRange || HOLDER.has(b.element.tag)) && /^(li|aside|td|th|caption|body)$/.test(b.element.tag) ? { ...b.element, tag: 'div' } : b.element) || { tag: inRange || b.source?.kind === 'range' || (b.source && HOLDER.has(b.type)) ? 'div' : /^[a-z][a-z0-9]*$/.test(b.type) ? b.type : 'p', attrs: [] };
    // An item goes in a list, and a paragraph does not stand between the items of one.
    const item = w.tag === 'li' && b.list === undefined, from = item ? listAt(look.element(n)) : null;
    const auto = item && !isList(parent) ? (from ? kindAt(from) : null) : !item && !inRange && b.list === undefined && isList(parent) ? null : undefined;
    const at = seat(b, parent, b.list === undefined ? auto : b.list);
    const f = dresser.dressBlock(auto ? { ...w, tag: 'div' } : b.list !== undefined && w.tag === 'li' ? { ...w, tag: 'p' } : w, b.format?.base, b.dir, stylesOf(b), at, prevIn(at));
    if (at) lastIn.set(at, f.el);
    const html = tagged(b, f, inline(b, f));
    return listFor(b) === undefined && !o.lists?.has(b.id) ? inList(html, auto) : listed(b, html);
  };
  /** A block's text in its element. */
  const tagged = (b: Block, f: Frame, text: string) => { const w = withOwn(o.as?.get(b.id) ?? f.wrap, b); return `${openTag(w)}${text}</${w.tag}>`; };
  const bodyEl = look.element(bodyNode) ?? null;
  const parentOf = (s: BlockSource | null, inRange: boolean): Element | null => {
    if (!s) return bodyEl;
    const el = look.element(s.node);
    return (inRange ? el : (el?.parent as Element | null | undefined)) ?? null;
  };
  const one = (b: Block, inRange: boolean, parent: Element | null) => (newTable.has(b) ? tableHtml(newTable.get(b)!, parent) : group.has(b) ? noteHtml(group.get(b)!, parent) : extra(b, inRange, parent));
  /** One that comes after: what is written before it is not the last (`:last-child`). */
  const NEXT: Element = dresser.element({ tag: 'i', attrs: [] }, null, null);
  /** A table from its elements. */
  const tableHtml = (t: TablePos, parent: Element | null, seated?: true): string => {
    const m = partsOf(t)!, el = dresser.element(m.wrap, parent, prevIn(parent));
    if (parent) lastIn.set(parent, el);
    const byRow = new Map<number, CellPos[]>();
    for (const c of t.cells) (byRow.get(c.row) ?? byRow.set(c.row, []).get(c.row)!).push(c);
    if (t.frame) {
      const own = items.get(t.cells[0]) ?? [];
      const inside = tables.placed.has(t.cells[0]) ? children(m.node as Node) : own.map((x) => ('cells' in x ? tableHtml(x, el) : group.has(x) ? noteHtml(group.get(x)!, el) : extra(x, false, el))).join('');
      return `${openTag(m.wrap)}${inside}</${m.wrap.tag}>`;
    }
    // Its caption is where the file has it, as its blocks are now.
    const said = seated ? ((m.node as Node | undefined)?.childNodes ?? []).filter((n) => n.tagName === 'caption' && onPath.has(n)).slice(0, 1) as Node[] : [];
    let out = openTag(m.wrap) + said.map(node).join('') + m.lead;
    if (m.cols.some((c) => c.attrs.length)) out += `<colgroup>${m.cols.map(openTag).join('')}</colgroup>`;
    let sect: Element | null = null, tr: Element | null = null;
    m.rows.forEach((row, r) => {
      if (!r || row.group !== m.rows[r - 1].group) {
        if (r) out += `</${m.rows[r - 1].group.tag}>`;
        sect = dresser.element(row.group, el, sect);
        tr = null;
        out += openTag(row.group);
      }
      tr = dresser.element(row.wrap, sect, tr);
      if (sect) sect.children = [tr, ...(m.rows[r + 1]?.group === row.group ? [NEXT] : [])];
      out += openTag(row.wrap);
      let td: Element | null = null;
      const cells = (byRow.get(r) ?? []).sort((a, b) => a.col - b.col);
      for (const c of cells) {
        const p = partOf(c, texts), span = [['colspan', c.colSpan], ['rowspan', c.rowSpan]] as const;
        const w: Wrap = { tag: p.wrap.tag, attrs: [...span.filter(([, n]) => n > 1).map(([name, n]) => ({ name, value: `${n}` })), ...withOwn(p.wrap, tables.placed.has(c) && p.node ? idIn(p.node as Node) : undefined).attrs.filter((a) => a.name !== 'colspan' && a.name !== 'rowspan')] };
        td = dresser.element(w, tr, td);
        tr.children = [td, ...(c === cells[cells.length - 1] ? [] : [NEXT])];
        const own = items.get(c);
        out += openTag(w);
        if (tables.placed.has(c)) out += children(p.node as Node);
        else if (own) for (const x of own) out += 'cells' in x ? tableHtml(x, td) : group.has(x) ? noteHtml(group.get(x)!, td) : extra(x, false, td);
        // Nothing the model holds, only what the file had there.
        else for (const n of ((p.node as Node | undefined)?.childNodes ?? []) as Node[]) out += outer(n);
        out += `</${w.tag}>`;
      }
      out += `</${row.wrap.tag}>`;
    });
    return `${out}${m.rows.length ? `</${m.rows[m.rows.length - 1].group.tag}>` : ''}</${m.wrap.tag}>`;
  };
  /** A note an edit made. It is out of the flow, so the elements around it do not see it. */
  const noteHtml = (bs: Block[], parent: Element | null): string => {
    if (bs[0].note === undefined) {
      const w: Wrap = { tag: 'li', attrs: [{ name: 'id', value: noteOf(bs[0])! }] }, there = isEndList(parent), section = there ? null : dresser.element({ tag: 'section', attrs: [{ name: 'role', value: 'doc-endnotes' }] }, parent, prevIn(parent));
      const list = section ? dresser.element({ tag: 'ol', attrs: [{ name: 'style', value: 'list-style-type: none; margin: 0; padding: 0' }] }, section, null) : parent, el = dresser.element(w, list, there ? prevIn(list) : null), html = `${openTag(w)}${bs.map((b) => extra(b, false, el)).join('')}</li>`;
      if (parent) lastIn.set(parent, section ?? el);
      return there ? html : ENDNOTES_OPEN + html + ENDNOTES_CLOSE;
    }
    const w: Wrap = { tag: 'aside', attrs: [{ name: 'role', value: 'doc-footnote' }, { name: 'id', value: noteOf(bs[0])! }, ...(bs[0].format?.noteArea ? [{ name: 'style', value: `--pagehtml-note-area: ${bs[0].format.noteArea}` }] : [])] };
    const el = dresser.element(w, parent, prevIn(parent));
    if (parent) lastIn.set(parent, el);
    return `${openTag(w)}${bs.map((b) => extra(b, false, el)).join('')}</aside>`;
  };
  /** What goes beside an endnote and is none stands between two parts of its list: the list ends before it, and goes on after it. */
  const beside = (s: BlockSource | null, inRange: boolean) => (b: Block): string => {
    const n = s?.node as Node | undefined;
    if (inRange || b.endnote !== undefined || !isEndnote(n)) return one(b, inRange, parentOf(s, inRange));
    const ol = n!.parentNode as Node, section = ol.parentNode as Node, again = (x: Node) => { const w = wrapOf(x, true); return openTag({ ...w, attrs: w.attrs.filter((a) => a.name !== BLOCK_ID) }); };
    return ENDNOTES_CLOSE + one(b, false, (look.element(section)?.parent as Element | null | undefined) ?? null) + again(section) + again(ol);
  };
  const extras = (s: BlockSource | null, inRange = false) => (after.get(s) ?? []).map(beside(s, inRange)).join('');
  const leading = (s: BlockSource, inRange = false) => (before.get(s) ?? []).map(beside(s, inRange)).join('');

  let stand: Set<unknown> | undefined;
  /** The nodes with a block of the whole document in them. */
  const standing = (): Set<unknown> => {
    if (!stand) {
      stand = new Set();
      const own = [...tables.roots].map((t) => ({ tree, node: partsOf(t)?.node, copy: false }));
      for (const b of [...doc.blocks.map((x) => ({ source: x.source })), ...own.map((source) => ({ source }))]) if (b.source?.tree === tree && !b.source.copy) for (let n = b.source.node as Node | null | undefined; n && !stand.has(n); n = n.parentNode as Node | null) stand.add(n);
    }
    return stand;
  };
  const children = (n: Node): string => {
    const kids = (n.tagName === 'template' ? (n.content?.childNodes ?? []) : n.childNodes ?? []) as Node[];
    const ranges = (byNode.get(n) ?? []).filter((s) => s.kind === 'range');
    // In a part of the document, an element that makes no block (an empty paragraph) goes with
    // the ones beside it: its margins and breaks meet theirs.
    let beside: boolean[] | undefined;
    if (o.only && !asRead && n.tagName !== 'html') {
      const all = pathOf(tree);
      beside = [];
      // Text beside blocks is a block too: one of these, or one that is not here.
      const here = (i: number) => onPath.has(kids[i]) || ranges.some((s) => i >= s.from! && i < s.to!);
      // One whose blocks were all taken out is not there to part them.
      const left = (i: number) => !here(i) && !standing().has(kids[i]);
      for (let i = 0, near = false; i < kids.length; i++) { if (all.has(kids[i]) && !left(i)) near = here(i); beside[i] = near && !all.has(kids[i]); }
      for (let i = kids.length - 1, near = false; i >= 0; i--) { if (all.has(kids[i]) && !left(i)) near = here(i); if (near && !all.has(kids[i])) beside[i] = true; }
    }
    let out = '';
    for (let i = 0; i < kids.length; i++) {
      if (beside?.[i] && !ranges.some((s) => i >= s.from! && i < s.to!)) { out += kept(() => node(kids[i])); continue; }
      const r = ranges.find((s) => s.from === i);
      if (r) {
        const b = primary.get(r);
        out += leading(r, true);
        if (b && !changed(b) && !o.as?.has(b.id) && listFor(b) === undefined) out += kept(() => { let s = ''; for (let k = r.from!; k < r.to!; k++) s += node(kids[k]); return s; });
        else if (b && !b.element && !o.as?.has(b.id) && listFor(b) === undefined) out += inline(b, dresser.inside(look.element(n)!));
        else if (b) {
          const el = look.element(n)!;
          const at = seat(b, el);
          const f = b.element || b.list !== undefined ? dresser.dressBlock(b.element ?? { tag: 'div', attrs: [] }, b.format?.base, b.dir, stylesOf(b), at, prevIn(at)) : { ...dresser.inside(el), ...(listFor(b) !== undefined ? { wrap: { tag: 'div', attrs: [] } } : {}) };
          out += listed(b, tagged(b, f, inline(b, f)));
        }
        out += extras(r, true);
        i = r.to! - 1;
        continue;
      }
      out += node(kids[i]);
    }
    return out;
  };

  /** In a block that is written as it was read: all of it, in a part of the document too. */
  let asRead = 0;
  const kept = (f: () => string) => { asRead++; const html = f(); asRead--; return html; };
  const node = (n: Node): string => {
    const html = written(n);
    const el = html ? look.element(n) : undefined;
    // An element written with other attributes has set itself.
    if (el?.parent && !(lastIn.get(el.parent)?.src === n)) lastIn.set(el.parent, el);
    return html;
  };
  const written = (n: Node): string => {
    const seat = seats.get(n);
    if (seat && !asRead) {
      const lead = leading(seat), t = whole.get(seat);
      const html = t ? tableHtml(t, parentOf(seat, false), true) : element(n), el = look.element(n);
      // The table itself stands before what follows it.
      if (el?.parent) lastIn.set(el.parent, el);
      return lead + html + extras(seat);
    }
    return element(n);
  };
  const said = !o.only && commentsNow(doc, tree) !== undefined;
  const element = (n: Node): string => {
    if (said && isReviewRegion(n)) return '';
    if (!onPath.has(n)) return n.nodeName === '#document' ? children(n) : o.only && !asRead && !(o.head && n.tagName === 'head') ? '' : outer(n);
    if (n.nodeName === '#document') return children(n);
    const own = (byNode.get(n) ?? []).find((s) => s.kind !== 'range');
    if (own?.kind === 'float') {
      const b = primary.get(own);
      return b ? floatHtml(b) : '';
    }
    if (own) {
      const b = primary.get(own);
      // Removed: the element goes, and what followed it in the document still comes after the block before.
      if (!b) return '';
      const lead = leading(own);
      // A footnote whose text is the aside itself, and that has more paragraphs now: a copy of
      // the aside would be no note (it has no id), so each paragraph is a div inside it.
      // So is one that was given an element of its own.
      if (holds(n) && (after.get(own)?.length || b.element || o.as?.has(b.id) || listFor(b) !== undefined)) {
        const el = look.element(n)!;
        const f = dresser.dressBlock(b.element ?? { tag: 'div', attrs: [] }, b.format?.base, b.dir, stylesOf(b), seat(b, el), null);
        const body = listed(b, tagged(b, f, changed(b) ? inline(b, f) : kept(() => children(n))));
        lastIn.set(el, f.el);
        return lead + openTag(withOwn(wrapOf(n), undefined)) + body + extras(own, true) + endTag(n);
      }
      const el = look.element(n)!;
      if (!changed(b) && !o.as?.has(b.id) && listFor(b) === undefined) { const own2 = start(n) + kept(() => children(n)) + endTag(n); lastIn.set(el.parent, el); return lead + own2 + extras(own); }
      // The element keeps its id while the block still starts with it.
      const id = idOf(n);
      const keepId = keepsId(own, b);
      const at = seat(b, el.parent as Element | null);
      const f = dresser.dressBlock(b.element ? { ...b.element, attrs: [...(keepId ? [{ name: 'id', value: id! }] : []), ...b.element.attrs] } : wrapOf(n, !keepId), b.format?.base, b.dir, stylesOf(b), at, prevIn(at));
      f.el.src = n;
      lastIn.set(at, f.el);
      return lead + listed(b, tagged(b, f, inline(b, f, keepId ? id : undefined))) + extras(own);
    }
    if (n.tagName === 'table' && !live.has(n)) return '';
    if (bare.has(n)) return node(bare.get(n)!).replace(/^<caption/, '<div').replace(/<\/caption>$/, '</div>');
    // Which kind of list it is, for the items an edit put after it.
    const el = /^[ou]l$/.test(n.tagName ?? '') && (edited || o.only) && live.has(n) ? look.element(n) : undefined;
    // A list, an item, a paragraph or a note with nothing left in it goes.
    if (!live.has(n) && (/^([ou]l|li|p|h[1-6])$/.test(n.tagName ?? '') || (n.tagName === 'aside' && n.attrs?.some((a) => a.name === 'role' && a.value === 'doc-footnote') && asides.has(n)))) { const inside = children(n); return /\S/.test(inside) ? startTag(n) + inside + endTag(n) : ''; }
    // So does an element of a section or of columns: what it says is of no text now, and is not to reach the next.
    if (!live.has(n) && !o.only && /^(div|section|article|main)$/.test(n.tagName ?? '')) { const x = look.element(n), c = x && look.computed(x); if (c && (c.float === 'left' || c.float === 'right' || c.absolute || c.page !== 'auto' || (c.columnCount ?? 1) > 1 || c.breakBefore !== 'auto' || c.counterSet.length)) return children(n); }
    return start(n) + (el ? KIND + kindOf(kindAt(el)) + KIND_END : '') + children(n) + endTag(n);
  };

  const doctype = (root.childNodes ?? []).find((c) => c.nodeName === '#documentType') as Node | undefined;
  // Blocks before every source (a paragraph put at the very start) go first in the body.
  const lead = extras(null);
  const body = (root.childNodes ?? []).filter((c) => c.nodeName !== '#documentType').map((c) => node(c as Node)).join('');
  const withLead = lead ? body.replace(/<body\b[^>]*>/i, (m) => m + lead) : body;
  // Comments (review.ts): as the file has them, or, when one changed, came or went, anew at the end of the body.
  const comments = o.only ? undefined : commentsNow(doc, tree), all = comments === undefined ? withLead : withLead.replace(/<\/body>(?![\s\S]*<\/body>)/i, (m) => comments + m);
  const text = withSaid(withEndnotes(withLists(`${doctype ? `<!DOCTYPE ${doctype.name ?? 'html'}>` : '<!DOCTYPE html>'}${all}`), edited || !!o.only), o.only ? undefined : tree);
  return text;
}

/** Lists of endnotes that an edit left with nothing in them go, and two it made one after the other are one. */
const withEndnotes = (html: string, edited: boolean) => (!edited || !html.includes('role="doc-endnotes"') ? html
  : html.replace(/<section(?=[^>]* role="doc-endnotes")(?:"[^"]*"|[^">])*>\s*(?:<ol(?:"[^"]*"|[^">])*>\s*<\/ol>\s*)?<\/section>/g, '').replaceAll(ENDNOTES_CLOSE + ENDNOTES_OPEN, ''));

/** What the file says of itself to an editor, where it is not what it was read with. */
function withSaid(html: string, tree?: SourceTree): string {
  if (tree && !!tree.track !== !!tree.trackRead) html = withMeta(html, 'track', tree.track ? 'on' : undefined);
  if (tree && tree.template !== tree.templateRead) html = withMeta(html, 'template', tree.template);
  return html;
}
function withMeta(html: string, name: string, value: string | undefined): string {
  const bare = html.replace(new RegExp(`\\s*<meta\\b[^>]*\\bname="pagehtml-${name}"[^>]*>`, 'gi'), '');
  return value ? bare.replace(/<meta\b[^>]*\bname="pagehtml"[^>]*>|(?=<\/head>)/i, (m) => `${m}${m ? '\n' : ''}<meta name="pagehtml-${name}" content="${value}">`) : bare;
}

/** The comments to write, when they are not those the file was read with: one whose text is gone goes with it. */
function commentsNow(doc: Doc, tree: SourceTree): string | undefined {
  if (!tree.comments?.size) return undefined;
  const used = commentPlaces(doc), had = new Set((JSON.parse(tree.commentsRead ?? '[]') as { id: string }[]).map((c) => c.id));
  const now = [...tree.comments.values()].filter((c) => used.has(c.id));
  // One that was on no text when it was read stays as it was, while nothing else changed.
  if (now.length === had.size && now.every((c) => had.has(c.id)) && JSON.stringify(now) === tree.commentsRead) return undefined;
  if (JSON.stringify([...tree.comments.values()]) === tree.commentsRead && [...had].every((id) => used.has(id) || tree.loose?.has(id))) return undefined;
  return commentsHtml(now);
}

/** A block with nothing in it is no block when the file is read; with a <br> alone it is an empty line. White space alone is nothing. */
const emptyLine = (text: string) => (/[^ \r\f]/.test(text) ? '' : '<br>');

/** The nodes a block came from or stood in when the file was read. */
const paths = new WeakMap<SourceTree, Set<unknown>>();
function pathOf(tree: SourceTree): Set<unknown> {
  let all = paths.get(tree);
  if (!all) {
    paths.set(tree, (all = new Set()));
    for (const s of tree.sources) if (s.kind === 'range') for (const n of ((s.node as Node).childNodes ?? []).slice(s.from, s.to)) all.add(n);
    for (const s of tree.sources) for (let n = s.node as Node | null | undefined; n && !all.has(n); n = n.parentNode as Node | null) all.add(n);
  }
  return all;
}

/** The document asks for Hebrew numbers that read as no ill word (`--pagehtml-hebrew-numbers: clean`). */
export const cleanNumbers = (doc: Doc): boolean => !!mainTree(doc)?.page?.cleanNumbers;
/** The tree most blocks came from. */
const trees = new WeakMap<Doc, { of: number; tree: SourceTree | undefined }>();
export function mainTree(doc: Doc): SourceTree | undefined {
  // Asked for each paragraph of a selection: counted again only when blocks came or went.
  const has = trees.get(doc);
  if (has?.of === doc.blocks.length) return has.tree;
  const tree = countTrees(doc);
  trees.set(doc, { of: doc.blocks.length, tree });
  return tree;
}
/** The document's blocks are of another tree now, with none come or gone. */
export const forgetTree = (doc: Doc, tree: SourceTree) => { trees.set(doc, { of: doc.blocks.length, tree }); };
function countTrees(doc: Doc): SourceTree | undefined {
  const count = new Map<SourceTree, number>();
  for (const b of doc.blocks) if (b.source) count.set(b.source.tree, (count.get(b.source.tree) ?? 0) + 1);
  let best: SourceTree | undefined, n = 0;
  for (const [t, k] of count) if (k > n) { best = t; n = k; }
  return best;
}

/** A document no file stands behind: each block as an element of its type, its runs in spans. */
function freshFile(doc: Doc): string {
  const blocks = doc.blocks.map((b) => {
    const tag = /^[a-z][a-z0-9]*$/.test(b.type) ? b.type : 'p';
    const body = (b.runs?.length ? b.runs : [{ start: 0, end: b.text.length, style: b.format?.base }]).map((r) => {
      const t = escText(b.text.slice(r.start, r.end)).replace(/\n/g, '<br>').replace(/\t/g, '<span style="white-space: pre">&#9;</span>');
      return r.style ? `<span style="${escAttr(asWritten(inlineCss(r.style)))}">${t}</span>` : t;
    }).join('');
    return `<${tag} dir="${b.dir}">${body}${emptyLine(b.text)}</${tag}>`;
  }).join('\n');
  return `<!DOCTYPE html><html><head><meta charset="utf-8"><meta name="pagehtml" content="${PROFILE_VERSION}"><style>${BASE_CSS}</style></head><body>\n${blocks}\n</body></html>`;
}

/** The document as it was before the looks of its tables changed: its tables one by one, in the order of the text. */
export function formerTables(doc: Doc): TablePos[] {
  const top = parse(writeDoc(doc)) as unknown as Node;
  const walk = (n: Node) => {
    if (/^(table|col|tr|t[dh])$/.test(n.tagName ?? '') && n.attrs) n.attrs = formerElement({ tag: n.tagName!, attrs: n.attrs }).attrs as typeof n.attrs;
    for (const k of n.childNodes ?? []) walk(k as Node);
  };
  walk(top);
  return tablesOf(readTree((top.childNodes ?? []).find((n) => n.tagName === 'html') ?? top).blocks);
}
/** The tables, each before those inside it, in the order of the text. */
export function tablesOf(blocks: Pick<Block, 'cell' | 'note'>[]): TablePos[] {
  const out = new Set<TablePos>();
  for (const b of blocks) { const up: TablePos[] = []; for (let c = b.note === undefined ? b.cell : undefined; c; c = c.table.parent) up.unshift(c.table); for (const t of up) out.add(t); }
  return [...out];
}
