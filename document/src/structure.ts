// What a file says of itself apart from its content:
// the edition it is of, and the one part a writer put at its end. Both are read from
// the tree and never from the text: words that look like a part are not one. A reader takes
// what it can from any file. What is not settled here must not be written over the source.
import { PROFILE_VERSION, settledEdition, type HtmlNode } from './html';

export const CHECKPOINTS_TYPE = 'application/x-pagehtml-checkpoints';
export const CONFIG_TYPE = 'application/x-pagehtml-config';
export const RENDERER_TYPE = 'application/x-pagehtml-renderer';

type Node = Omit<HtmlNode, 'childNodes'> & { data?: string; parentNode?: Node | null; childNodes?: Node[]; sourceCodeLocation?: { startOffset: number; endOffset: number; startTag?: { startOffset: number; endOffset: number } } | null };
type Piece = 'checkpoints' | 'config' | 'renderer' | 'loader';

export interface Structure {
  /** The number all its declarations agree on. Missing: none is settled. */
  edition?: number;
  /** What is wrong with the declarations, in words for a report. */
  editionFaults: string[];
  /** The declarations, in the head and out of it, and those of the head alone. */
  declared: Node[];
  inHead: Node[];
  /** The part is where it should be, and only pieces of a part are in it. */
  part: 'none' | 'sure' | 'doubt';
  /** What is wrong with the part: with where it is, or with what is in it. */
  partFaults: string[];
  /** The part and its pieces: what a writer takes out before it puts its own. No text of the document is in them. */
  nodes: Node[];
  /** Elements that say they are a part and hold something of the document, as when the end of one was lost: they are read and written as any other. */
  opened: Node[];
  /** The pieces of a sure part, each there once. */
  pieces: Partial<Record<Piece, Node>>;
}

/** On the one element a renderer is in, the last of the body. */
export const PART = 'data-pagehtml-renderer';
const attr = (n: Node, name: string) => n.attrs?.find((a) => a.name === name)?.value;
const textOf = (n: Node) => (n.childNodes ?? []).map((c) => c.value ?? '').join('');
const pieceOf = (n: Node): Piece | undefined => {
  if (n.tagName !== 'script') return undefined;
  const type = attr(n, 'type');
  if (type === undefined) return /DecompressionStream/.test(textOf(n)) ? 'loader' : undefined;
  return /^application\/x-pagehtml-(checkpoints|config|renderer)$/.exec(type)?.[1] as Piece | undefined;
};
const isBase64 = (s: string) => /^\s*[A-Za-z0-9+/]+={0,2}\s*$/.test(s);
const blank = (n: Node) => n.nodeName === '#text' && !/[^ \t\n\r\f]/.test(n.value ?? '');
const isPart = (n: Node) => attr(n, PART) !== undefined;
/** A script in a part is no text of the document, whoever wrote it. */
const isScript = (n: Node) => n.tagName === 'script';
/** Something of the document is in this part. Its pieces and other parts are none of it. */
const holds = (n: Node): boolean => (n.childNodes ?? []).some((c) => !blank(c) && c.nodeName !== '#comment' && !isScript(c) && !(isPart(c) && !holds(c)));
/** A part that holds something of the document is no part: what is in it is read, whatever the element says. */
export const openedPart = (n: unknown): boolean => isPart(n as Node) && holds(n as Node);

/** `doc`: the parsed document (parse5's tree). */
export function structureOf(doc: unknown): Structure {
  const parts: Node[] = [], opened: Node[] = [], pieces: Node[] = [], declared: Node[] = [], heads: Node[] = [];
  const stack: [Node, boolean][] = [[doc as Node, false]];
  while (stack.length) {
    const [n, inHead] = stack.pop()!;
    if (isPart(n)) (holds(n) ? opened : parts).push(n);
    else if (pieceOf(n)) pieces.push(n);
    else if (n.tagName === 'meta' && /^pagehtml$/i.test(attr(n, 'name') ?? '')) { declared.push(n); if (inHead) heads.push(n); }
    const kids = n.childNodes ?? [];
    for (let i = kids.length - 1; i >= 0; i--) stack.push([kids[i], inHead || n.tagName === 'head']);
  }

  const editionFaults: string[] = [], said = heads.map((n) => attr(n, 'content') ?? ''), good = said.filter((v) => /^[1-9]\d{0,8}$/.test(v));
  if (!said.length) editionFaults.push('no <meta name="pagehtml">');
  for (const v of new Set(said)) if (!good.includes(v)) editionFaults.push(`edition said as "${v.slice(0, 20)}", which is no number of one`);
  const one = new Set(good);
  if (one.size > 1) editionFaults.push(`editions ${[...one].join(' and ')} in one file`);
  else if (good.length > 1) editionFaults.push(`edition ${good[0]} said ${good.length} times`);
  if (declared.length > heads.length) editionFaults.push('edition said outside the head');
  const edition = settledEdition(said);

  const partFaults: string[] = [], found: Structure['pieces'] = {}, all = [...parts, ...pieces];
  const out = (part: Structure['part']): Structure => ({ ...(edition !== undefined ? { edition } : {}), editionFaults, declared, inHead: heads, part, partFaults, nodes: all, opened, pieces: part === 'sure' ? found : {} });
  if (!parts.length && !opened.length && !pieces.length) return out('none');
  const [part] = parts, n = parts.length + opened.length;
  if (opened.length) partFaults.push('something of the document inside the part');
  if (n > 1) partFaults.push(`${n} parts, where one is the most`);
  if (partFaults.length) return out('doubt');
  if (part && (part.tagName !== 'div' || part.parentNode?.tagName !== 'body')) partFaults.push('a part that is not a div right in the body');
  if (part?.parentNode && part.parentNode.childNodes!.slice(part.parentNode.childNodes!.indexOf(part) + 1).some((x) => !blank(x))) partFaults.push('something of the document after the part');
  if (pieces.some((x) => !part || x.parentNode !== part)) partFaults.push('pieces of a renderer outside a part');
  if (partFaults.length) return out('doubt');

  const between = part.childNodes!.filter((x) => !blank(x) && x.nodeName !== '#comment'), count = new Map<Piece, number>();
  if (attr(part, 'hidden') === undefined) partFaults.push('a part that is not hidden');
  const ours = between.filter((n) => pieceOf(n));
  for (const n of ours) { const p = pieceOf(n)!; count.set(p, (count.get(p) ?? 0) + 1); found[p] ??= n; }
  if (!between.length) partFaults.push('a part with nothing in it');
  if (part.childNodes!.some((x) => x.nodeName === '#comment')) partFaults.push('a comment in the part');
  // What another program put there is its own matter.
  if (ours.length < between.length) return out('sure');
  for (const [p, n] of count) if (n > 1) { partFaults.push(`${n} of the ${p} in one part`); delete found[p]; }
  const has = (p: Piece) => count.has(p);
  if (has('config') || has('renderer') || has('loader')) for (const p of ['config', 'renderer', 'loader'] as const) if (!has(p)) partFaults.push(`a renderer without its ${p}`);
  for (const p of ['checkpoints', 'renderer'] as const) if (found[p] && !isBase64(textOf(found[p]))) { partFaults.push(`the ${p} of the part are not Base64`); delete found[p]; }
  if (found.config) try { const c: unknown = JSON.parse(textOf(found.config)); if (!c || typeof c !== 'object') throw c; } catch { partFaults.push('the config of the part is not JSON'); delete found.config; }
  return out('sure');
}

/** The text of a piece. */
export const pieceText = (s: Structure, p: Piece): string | undefined => { const n = s.pieces[p]; return n && textOf(n); };

/** Why a file of this structure must not be written over: its edition is not one, or what is of its part is not known. Empty: it may be. */
export const unsettled = (s: Structure): string[] => [...s.editionFaults, ...(s.part === 'doubt' ? s.partFaults : [])];

/**
 * The document as content alone: `write` runs with no part in the tree and one declaration at
 * the most, and the tree is afterwards as it was. A file whose edition is not settled was read as
 * this one, and what is written says so.
 */
export function asContent(s: Structure, write: () => string): string {
  const was: [Node, Partial<Node>][] = [], keep = s.edition !== undefined ? s.inHead[0] : undefined;
  const set = (n: Node, now: Partial<Node>) => { was.push([n, { ...n }]); Object.assign(n, now);
    // The serializer tells an element by its having a name at all.
    if (now.nodeName) delete n.tagName; };
  try {
    for (const n of [...s.nodes, ...s.declared.filter((x) => x !== keep)]) set(n, { nodeName: '#text', tagName: undefined, value: '', childNodes: undefined, attrs: undefined });
    for (const n of s.opened) set(n, { attrs: n.attrs!.filter((a) => a.name !== PART && a.name !== 'hidden') });
    const html = write();
    return keep ? html : html.replace(/<head\b[^>]*>/i, (m) => `${m}<meta name="pagehtml" content="${PROFILE_VERSION}">`);
  } finally { for (const [n, x] of was.reverse()) { if (!('tagName' in x)) delete n.tagName; Object.assign(n, x); } }
}
