// What a program with no renderer of ours needs to print a wide table whole:
// the share each one was made smaller by, on the table, and rules of print alone. A reader of the format skips both.
import { parse } from 'parse5';
import type { Block, Doc } from './model';

/** A table that is as wide as it may be only by what CSS has not: which `table` of the file it is, and the share of its size it fits in. */
export interface TablePrint { at: number; share: number }
/** What the layout of a file gives for its saving. */
export interface Laid { checkpoints: Uint8Array; tables?: TablePrint[] }

const START = '<style data-pagehtml-print>', MARK = 'data-pagehtml-fit';
type Node = { nodeName: string; childNodes?: Node[]; parentNode?: Node | null; sourceCodeLocation?: { startOffset: number } | null };
const tablesIn = (root: unknown): Node[] => {
  const out: Node[] = [], walk = (n: Node) => { if (n.nodeName === 'table') out.push(n); for (const c of n.childNodes ?? []) walk(c); };
  walk(root as Node);
  return out;
};

/** The tables of the document that hold these blocks, each the outermost: their places among all the `table` elements of its file. */
export function tablePrints(doc: Doc, blocks: { block: number; share: number }[]): TablePrint[] {
  const out: TablePrint[] = [], places = new Map<unknown, Map<Node, number>>();
  for (const { block, share } of blocks) {
    const source = (doc.get(block) as Block).source, root = source?.tree.root;
    if (!root) continue;
    let all = places.get(root), top: Node | undefined;
    if (!all) places.set(root, (all = new Map(tablesIn(root).map((n, i) => [n, i]))));
    for (let n = source!.node as Node | null | undefined; n; n = n.parentNode) if (n.nodeName === 'table') top = n;
    const at = top && all.get(top);
    if (at !== undefined) out.push({ at, share });
  }
  return out;
}

/** The file with no word of an earlier save on how its tables are printed elsewhere. */
export function withoutPrint(html: string): string {
  // Written again by a parser it has an empty value.
  const a = html.search(/<style data-pagehtml-print(="")?>/);
  if (a >= 0) html = html.slice(0, a) + html.slice(html.indexOf('</style>', a) + '</style>'.length);
  return html.includes(MARK) ? html.replace(new RegExp(`(<table\\b[^>]*?) ${MARK}="[^"]*"`, 'g'), '$1') : html;
}

/** And with what it is now. */
export function withPrint(html: string, tables: TablePrint[]): string {
  html = withoutPrint(html);
  if (!tables.length) return html;
  const all = tablesIn(parse(html, { sourceCodeLocationInfo: true })), T = `table[${MARK}]`;
  const marks = tables.flatMap(({ at, share }) => { const from = all[at]?.sourceCodeLocation?.startOffset; return from === undefined ? [] : [{ from: from + '<table'.length, share: String(share) }]; }).sort((a, b) => b.from - a.from);
  if (!marks.length) return html;
  for (const { from, share } of marks) html = `${html.slice(0, from)} ${MARK}="${share}"${html.slice(from)}`;
  const shares = [...new Set(marks.map((m) => m.share))].filter((s) => s !== '1').sort();
  const css = `@media print {
${T} { overflow-wrap: anywhere; writing-mode: horizontal-tb !important; }
${T} > * > tr > * { padding-left: 1mm !important; padding-right: 1mm !important; }
${shares.map((s) => `table[${MARK}="${s}"] { zoom: ${s}; }\n`).join('')}@supports (position: running(x)) {
${T} { word-break: break-all; }
${shares.map((s) => `table[${MARK}="${s}"] { font-size: ${s}em; }\n`).join('')}}
}`;
  const block = `${START}${css}</style>`, end = html.search(/<\/head\s*>/i);
  return end >= 0 ? html.slice(0, end) + block + html.slice(end) : block + html;
}
