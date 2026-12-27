// The lasting id of a paragraph: `data-pagehtml-block`, on the element that
// holds its text and on the rows of tables. Eight hex digits below 80000000, the shape of
// Word's w14:paraId. It says which paragraph this is from one version of a file to the next;
// what draws the file has no use for it. An editor names what has none.
import { tableSource, type Block, type Doc, type TablePos, type Wrap } from './model';

export const BLOCK_ID = 'data-pagehtml-block';
/** A value as the file may hold it, in small letters. Undefined: it is none. */
export const blockIdOf = (v: string | undefined): string | undefined => (v !== undefined && /^[0-7][0-9a-f]{7}$/i.test(v) && !/^0+$/.test(v) ? v.toLowerCase() : undefined);

/** An element with this id, and no other. */
export function withBlockId(w: Wrap, id: string | undefined): Wrap {
  const has = w.attrs.find((a) => a.name === BLOCK_ID);
  if (!has && id === undefined) return w;
  if (has && blockIdOf(has.value) === id) return w;
  return { ...w, attrs: [...w.attrs.filter((a) => a !== has), ...(id !== undefined ? [{ name: BLOCK_ID, value: id }] : [])] };
}

/** The end of a paragraph that was put in or taken out where the text before it was not (`data-pagehtml-end`): without it this paragraph and the next are one. */
export interface BlockEnd { kind: 'ins' | 'del'; author: string; time: string; /** A space was written at this end, or at the start of the next: nothing is seen of it here, and it stands between the two when they are one. */ space?: true }
const END = 'data-pagehtml-end';
export function blockEndOf(attrs: Wrap['attrs'] | undefined): BlockEnd | undefined {
  const of = (n: string) => attrs?.find((a) => a.name === n)?.value, kind = of(END);
  return kind === 'ins' || kind === 'del' ? { kind, author: of(`${END}-author`) ?? '', time: of(`${END}-time`) ?? '' } : undefined;
}
export const sameEnd = (a: BlockEnd | undefined | null, b: BlockEnd | undefined | null) => (a && b ? a.kind === b.kind && a.author === b.author && a.time === b.time && !a.space === !b.space : !a === !b);
/** An element as the paragraph in it has it: with its lasting id and what is said of its end, or, for none, without them. */
export function withOwn(w: Wrap, b: Pick<Block, 'blockId' | 'end'> | undefined): Wrap {
  w = withBlockId(w, b?.blockId);
  if (sameEnd(blockEndOf(w.attrs), b?.end && { ...b.end, space: undefined })) return w;
  return { ...w, attrs: [...w.attrs.filter((a) => a.name !== END && !a.name.startsWith(`${END}-`)), ...(b?.end ? [{ name: END, value: b.end.kind }, ...(b.end.author ? [{ name: `${END}-author`, value: b.end.author }] : []), ...(b.end.time ? [{ name: `${END}-time`, value: b.end.time }] : [])] : [])] };
}

/** The attributes of each row of the document's tables, those inside others too. */
function* rowsOf(blocks: Pick<Block, 'cell' | 'note'>[]): Generator<{ attrs: Wrap['attrs'] }> {
  const seen = new Set<TablePos>();
  for (const b of blocks) for (let c = b.cell; c && !seen.has(c.table); c = c.table.parent) {
    seen.add(c.table);
    for (const r of c.table.made?.rows ?? []) yield r.wrap;
    if (!c.table.made) for (const r of tableSource.get(c.table)?.rows ?? []) yield r.el as { attrs: Wrap['attrs'] };
  }
}

/** Ids a file has twice: the first paragraph keeps its own. How many lost theirs. */
export function apartIds(blocks: Pick<Block, 'cell' | 'note' | 'blockId'>[]): number {
  const seen = new Set<string>();
  let twice = 0;
  for (const b of blocks) {
    if (b.blockId === undefined) continue;
    if (seen.has(b.blockId)) { delete b.blockId; twice++; } else seen.add(b.blockId);
  }
  for (const r of rowsOf(blocks)) {
    const id = blockIdOf(r.attrs?.find((a) => a.name === BLOCK_ID)?.value);
    if (id !== undefined && seen.has(id)) twice++; else if (id !== undefined) seen.add(id);
  }
  return twice;
}

const used = new WeakMap<Doc, Set<string>>();
/** An id no paragraph of this document has, or had since it was opened. */
export function newBlockId(doc: Doc): string {
  let all = used.get(doc);
  if (!all) {
    used.set(doc, (all = new Set()));
    for (const b of doc.blocks) if (b.blockId !== undefined) all.add(b.blockId);
    for (const r of rowsOf(doc.blocks)) { const id = blockIdOf(r.attrs.find((a) => a.name === BLOCK_ID)?.value); if (id !== undefined) all.add(id); }
  }
  let id: string;
  do id = (1 + Math.floor(Math.random() * 0x7ffffffe)).toString(16).padStart(8, '0'); while (all.has(id));
  all.add(id);
  return id;
}

/** Every paragraph and every row has an id of its own from here on. */
export function nameBlocks(doc: Doc) {
  for (const b of doc.blocks) b.blockId ??= newBlockId(doc);
  nameRows(doc);
}

/** The rows alone: a row an edit made has none until the file is written. */
export function nameRows(doc: Doc) {
  const seen = new Set(doc.blocks.map((b) => b.blockId));
  for (const r of rowsOf(doc.blocks)) {
    let id = blockIdOf(r.attrs.find((a) => a.name === BLOCK_ID)?.value);
    if (id === undefined || seen.has(id)) r.attrs = withBlockId({ tag: 'tr', attrs: r.attrs }, (id = newBlockId(doc))).attrs;
    seen.add(id);
  }
}

/** The lasting ids of a table's rows, by their place. */
export const rowBlockIds = (t: TablePos): (string | undefined)[] => (t.made ? t.made.rows.map((r) => r.wrap) : (tableSource.get(t)?.rows ?? []).map((r) => r.el as { attrs?: Wrap['attrs'] })).map((r) => blockIdOf(r.attrs?.find((a) => a.name === BLOCK_ID)?.value));
