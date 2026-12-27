// The elements of tables: the ones a table was read from, or those an edit gave it.
// A table an edit made or changed is written from them, with every table around it and in it.
import { serializeOuter } from 'parse5';
import type { HtmlNode } from './html';
import { cellSource, tableSource, type Block, type CellPos, type Doc, type MadeTable, type SourceTree, type TablePos, type Wrap } from './model';

type Node = HtmlNode & { parentNode?: Node | null };
const wrapOf = (n: unknown): Wrap => ({ tag: (n as Node).tagName!, attrs: ((n as Node).attrs ?? []) as Wrap['attrs'] });

export function rootOf(c: CellPos): TablePos { let t = c.table; while (t.parent) t = t.parent.table; return t; }

/** The cell of this table a block is in, itself or through tables inside it. */
export function cellIn(b: Pick<Block, 'cell' | 'note'>, t: TablePos): CellPos | undefined {
  if (b.note !== undefined) return undefined;
  for (let c = b.cell; c; c = c.table.parent) if (c.table === t) return c;
  return undefined;
}

/** The table's elements. Undefined: it has none (it was made by hand, in a test). */
export function partsOf(t: TablePos): MadeTable | undefined {
  if (t.made) return t.made;
  // A box of paragraphs is one element.
  if (t.frame) { const n = cellSource.get(t.cells[0]); return n ? { wrap: wrapOf(n), lead: '', cols: [], rows: [], node: n } : undefined; }
  const s = tableSource.get(t);
  if (!s) return undefined;
  const groups = new Map<unknown, Wrap>();
  const group = (n: unknown): Wrap => groups.get(n) ?? groups.set(n, n ? wrapOf(n) : { tag: 'tbody', attrs: [] }).get(n)!;
  return {
    wrap: wrapOf(s.el), lead: s.lead.map((n) => serializeOuter(n as never)).join(''), node: s.el,
    cols: Array.from({ length: t.cols }, (_, k) => ({ tag: 'col', attrs: s.cols[k]?.attrs ?? [] })),
    rows: s.rows.map((r) => ({ wrap: wrapOf(r.el), group: group(r.group) })),
  };
}

/** A cell's element, without its spans. */
export function partOf(c: CellPos, texts?: Set<unknown>): NonNullable<CellPos['made']> {
  if (c.made) return c.made;
  const node = cellSource.get(c), w = node ? wrapOf(node) : { tag: 'td', attrs: [] };
  // Text straight in the cell has its `id`: it is written at its place in the text.
  return { wrap: { tag: w.tag, attrs: w.attrs.filter((a) => !/^(col|row)span$/.test(a.name) && !(a.name === 'id' && texts?.has(node))) }, ...(node ? { node } : {}) };
}

export interface Written {
  /** The outermost tables that are written from their elements: an edit made or changed them, or one inside them. */
  roots: Set<TablePos>;
  /** Their cells whose content still stands in the file where it was read, and is written from there. */
  placed: Set<CellPos>;
  /** The elements of those tables in the file, and of those cells. */
  tables: Set<unknown>; cells: Set<unknown>;
}

export function writtenTables(doc: Doc, tree: SourceTree | undefined): Written {
  const out: Written = { roots: new Set(), placed: new Set(), tables: new Set(), cells: new Set() };
  const all = new Map<TablePos, TablePos>(), held = new Map<CellPos, Block[]>();
  const stands = (b: Block) => !!b.source && b.source.tree === tree && !b.source.copy;
  for (const b of doc.blocks) {
    if (b.note !== undefined) continue;
    for (let c = b.cell; c; c = c.table.parent) { (held.get(c) ?? held.set(c, []).get(c)!).push(b); if (!all.has(c.table)) all.set(c.table, rootOf(c)); }
  }
  for (const [t, root] of all) if (t.made) out.roots.add(root);
  // A cell with paragraphs and none that has a place in the file.
  for (const [c, bs] of held) { const root = all.get(c.table)!; if (!out.roots.has(root) && partsOf(root) && !bs.some(stands)) out.roots.add(root); }
  if (!out.roots.size) return out;
  const nodes = new Map<unknown, CellPos | null>();
  for (const [t, root] of all) if (out.roots.has(root)) {
    const n = partsOf(t)?.node;
    if (n) out.tables.add(n);
    for (const c of t.cells) { const m = c.made?.node ?? cellSource.get(c); if (m) nodes.set(m, nodes.has(m) ? null : c); }
  }
  const inside = (n: Node | null | undefined, cell: unknown) => { for (n = n?.parentNode; n; n = n.parentNode) if (n === cell) return true; return false; };
  for (const [node, c] of nodes) {
    const bs = c && held.get(c);
    if (!bs || !stands(bs[0]) || !bs.every((b) => !stands(b) || (b.source!.kind === 'range' && b.source!.node === node) || inside(b.source!.node as Node, node))) continue;
    out.placed.add(c);
    out.cells.add(node);
  }
  return out;
}

/** The outermost tables that are written from their elements. */
export const madeTables = (doc: Doc, tree: SourceTree | undefined): Set<TablePos> => writtenTables(doc, tree).roots;

/** The cells that have text of their own, not in an element. */
export function textCells(sources: { kind: string; node: unknown }[]): Set<unknown> {
  return new Set(sources.filter((s) => s.kind !== 'range' && /^t[dh]$/.test((s.node as Node).tagName ?? '')).map((s) => s.node));
}

/** Tables read anew have the elements of those they were written from. `pairs`: cells that hold the same block. */
export function carryParts(pairs: [CellPos | undefined, CellPos | undefined][], made: boolean, texts?: Set<unknown>) {
  const done = new Set<TablePos>();
  for (let [a, b] of pairs) for (; a && b && !done.has(b.table); a = a.table.parent, b = b.table.parent) {
    const from = a.table, to = b.table;
    done.add(to);
    to.id = from.id;
    const cells = new Map(from.cells.map((c) => [`${c.row} ${c.col}`, c]));
    if (made || from.made) {
      const parts = partsOf(from);
      if (parts) to.made = parts;
      for (const c of to.cells) { const x = cells.get(`${c.row} ${c.col}`); if (x) c.made = partOf(x, texts); }
    } else {
      const s = tableSource.get(from);
      if (s) tableSource.set(to, s);
      for (const c of to.cells) { const x = cells.get(`${c.row} ${c.col}`), n = x && cellSource.get(x); if (n) cellSource.set(c, n); }
    }
  }
}
