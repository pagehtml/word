// What a browser would run in a file, or be taken elsewhere by, outside the renderer's part ("קובץ ממקור לא
// מוכר"). A reader of ours runs none of it, but whoever opens in a browser what we write would. So it is found in the tree
// of a file that is opened, never by words that look like it, and is not in what is written from it: the source stays as it is.
import { parse } from 'parse5';
import { FileError } from './parse';
import type { HtmlNode } from './html';
import { structureOf } from './structure';

type Place = { startOffset: number; endOffset: number; startTag?: { startOffset: number; endOffset: number }; endTag?: object };
type Attr = { name: string; value: string; prefix?: string };
type Node = Omit<HtmlNode, 'childNodes' | 'attrs'> & { attrs?: Attr[]; childNodes?: Node[]; content?: Node; namespaceURI?: string; sourceCodeLocation?: Place | null };

/** What goes whole. The words in an `object` are of the document, and only what it names goes. */
const WHOLE: Record<string, string> = { script: 'script', iframe: 'frame', frame: 'frame', embed: 'frame', base: 'base' };
const RUNS = /^(?:(?:java|vb|live)script:|data:(?:text\/(?:html|xml)|application\/(?:xhtml\+)?xml|image\/svg))/i;
const LINKS = /^(?:href|action|formaction|src|data|srcdoc)$/, MOVES = /^(?:values|to|from|by)$/;
// Letters a browser passes over in an address.
const address = (v: string) => v.replace(/[\u0000-\u0020]+/g, '');

/** What is wrong with an attribute, or nothing. */
function wrong(tag: string, { name, value }: Attr): string | undefined {
  if (/^on./i.test(name)) return 'handler';
  const n = name.toLowerCase().replace(/^xlink:/, '');
  if (n === 'srcdoc' || (tag === 'object' || tag === 'applet') && /^(?:data|classid|code|codebase|archive)$/.test(n)) return 'frame';
  if (MOVES.test(n)) return value.split(';').some((v) => /^(?:java|vb)script:/i.test(address(v))) ? 'link' : undefined;
  // A picture is data, and in a picture nothing runs.
  if (!LINKS.test(n) || /^(?:img|image|source)$/.test(tag)) return undefined;
  return RUNS.test(address(value)) ? 'link' : undefined;
}

export type Code = Map<string, number>;
/** The code in a parsed document, by its kind, and the nodes that hold it. */
function codeIn(root: unknown): { found: Code; whole: Node[]; tags: Node[] } {
  const found: Code = new Map(), whole: Node[] = [], tags: Node[] = [], stack = [root as Node], bump = (k: string) => found.set(k, (found.get(k) ?? 0) + 1);
  let part: Set<unknown> | undefined;
  while (stack.length) {
    const n = stack.pop()!, tag = n.tagName ?? '';
    const all = Object.hasOwn(WHOLE, tag) ? WHOLE[tag] : tag === 'meta' && n.attrs?.some((a) => a.name === 'http-equiv' && /^\s*refresh\s*$/i.test(a.value)) ? 'base' : undefined;
    // The pieces of a renderer are the writer's to take out, wherever they are.
    if (all && !(tag === 'script' && (part ??= new Set<unknown>(structureOf(root).nodes)).has(n))) { bump(all); whole.push(n); continue; }
    const bad = (n.attrs ?? []).flatMap((a) => wrong(tag, a) ?? []);
    if (bad.length) { bad.forEach(bump); tags.push(n); }
    for (const c of n.childNodes ?? []) stack.push(c);
    if (n.content) stack.push(n.content);
  }
  return { found, whole, tags };
}

export const codeOf = (root: unknown): Code => codeIn(root).found;

const said = (v: string) => v.replace(/&/g, '&amp;').replace(/\u00a0/g, '&nbsp;').replace(/"/g, '&quot;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

/** The file without its code, and all else letter for letter. */
export function withoutCode(html: string): string {
  for (let round = 0; round < 8; round++) {
    const { found, whole, tags } = codeIn(parse(html, { sourceCodeLocationInfo: true }));
    if (!found.size) return html;
    const cuts = new Map<number, [number, string]>();
    for (const { sourceCodeLocation: at, namespaceURI: of } of whole) if (at) {
      // One that is never closed goes on to the end of the file, and parse5 says only where it starts.
      const open = at.startTag && !at.endTag && at.endOffset < at.startTag.endOffset;
      cuts.set(at.startOffset, [!open ? at.endOffset : /svg|Math/.test(of ?? '') ? at.startTag!.endOffset : html.length, '']);
    }
    // The tag is written again from what was read of it: a second attribute of a name, which was passed over, would now be the first.
    for (const n of tags) {
      const at = n.sourceCodeLocation?.startTag ?? n.sourceCodeLocation;
      if (!at || cuts.has(at.startOffset)) continue;
      const old = html.slice(at.startOffset, at.endOffset), kept = n.attrs!.filter((a) => !wrong(n.tagName!, a));
      cuts.set(at.startOffset, [at.endOffset, `<${n.tagName}${kept.map((a) => ` ${a.prefix ? `${a.prefix}:` : ''}${a.name}="${said(a.value)}"`).join('')}${/\/>$/.test(old) ? '/' : ''}>`]);
    }
    let out = '', from = 0;
    for (const [a, [b, by]] of [...cuts].sort((x, y) => x[0] - y[0])) { if (a < from) continue; out += html.slice(from, a) + by; from = Math.max(from, b); }
    html = out + html.slice(from);
  }
  // What was cut let something else be read as code, again and again: made for that.
  throw new FileError('the file has code that cannot be taken off', 'open.has-code');
}
