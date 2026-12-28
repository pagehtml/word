// A running head as a document of its own, to write in, and back. In the file it is
// an element out of the text (`position: running(name)`); its blocks
// are no blocks of the Doc, so whoever edits it edits a small document that has the same
// stylesheet and only what is in the element, and puts its content back as a change of the
// file's tree (sections.ts, `head`).
import { FONTS_NOTE } from './fonts';
import { parse, parseFragment, serialize, serializeOuter } from 'parse5';
import { topRules } from './css';
import type { HtmlNode } from './html';
import type { Block, Doc, InlineStyle } from './model';
import type { ContentPart, CounterStyle } from './page';
import { refCss, refWrap, type Ref } from './fields';
import { familyCss } from './styles';
import { mainTree, writeDoc } from './serialize';
import type { Element } from './style';

type Node = HtmlNode & { parentNode?: Node | null };
interface Computing { element(n: unknown): Element | undefined | null; computed(el: Element): { running?: string } }
const htmlOf = (doc: Doc) => ((parse(writeDoc(doc)) as unknown as HtmlNode).childNodes ?? []).find((n) => n.tagName === 'html')! as Node;
const find = (n: Node, test: (n: Node) => boolean): Node | undefined => { if (test(n)) return n; for (const c of (n.childNodes ?? []) as Node[]) { const x = find(c, test); if (x) return x; } return undefined; };
const attr = (n: Node, name: string) => n.attrs?.find((a) => a.name === name)?.value;
/** A sheet of the document itself, and not one a save writes and replaces: of the fonts, or of print elsewhere. */
const ownSheet = (n: Node) => n.tagName === 'style' && attr(n, 'data-pagehtml-print') === undefined && !(n.childNodes?.[0] as { value?: string } | undefined)?.value?.startsWith(FONTS_NOTE);
/** The wrapper of what is written, in the small document. */
const ID = 'running-head';

/** The running elements of a tree of the file, by name, in the order of the file; the first of a name is the one that counts. */
export function runningNodes(top: Node, look: Computing): Map<string, Node> {
  const out = new Map<string, Node>();
  const walk = (n: Node) => {
    const el = n.tagName ? look.element(n) : undefined, name = el ? look.computed(el).running : undefined;
    if (name !== undefined) { if (!out.has(name)) out.set(name, n); return; }
    for (const c of (n.childNodes ?? []) as Node[]) walk(c);
  };
  walk(find(top, (n) => n.tagName === 'body') ?? top);
  return out;
}

/** The names of the running elements the document has. */
export const headNames = (doc: Doc): string[] => Object.keys(mainTree(doc)?.page?.running ?? {});
/** A name no running element has. */
export function freeHead(doc: Doc): string { const has = new Set(headNames(doc)), css = JSON.stringify(mainTree(doc)?.page?.kinds ?? ''); let n = 1; while (has.has(`head-${n}`) || css.includes(`"head-${n}"`)) n++; return `head-${n}`; }

export type HeadSide = 'left' | 'center' | 'right';
/** What the boxes of a row say, as a paragraph to go on writing in: each where it stands in the row and in its letters. `at`: the one the
    caret goes to, which has its place though it is empty. `named`: what a named string is called. The word of the next page has no such field. */
export function headLine(row: Partial<Record<HeadSide, { parts: ContentPart[]; style?: InlineStyle }>>, at: HeadSide, dir: 'ltr' | 'rtl', room: number, named: (s: string) => string): { html: string; before: number } {
  const esc = (t: string) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');
  const css = (s: InlineStyle) => `font-family: ${familyCss(s.fontFamily)}; font-size: ${+(s.fontSize * 0.75).toFixed(3)}pt; font-weight: ${s.fontWeight}; font-style: ${s.fontStyle}; color: ${s.color}`;
  const field = (ref: Ref, text: string) => `<span style="${esc(refWrap(ref).attrs.find((a) => a.name === 'style')!.value)}">${esc(text)}</span>`;
  const said = (p: ContentPart) => ('text' in p ? esc(p.text) : 'counter' in p ? field({ target: '', style: p.style, what: p.counter === 'page' ? 'here' : 'all' }, '1') : 'string' in p ? field({ target: p.string, style: 'decimal', what: 'string', which: p.which }, named(p.string) || '1') : '');
  const order = headOrder(dir), text = (s: HeadSide) => (row[s]?.parts ?? []).map(said).join('');
  const full = order.filter((s) => s === at || text(s)), look = (row[at] ?? row[full.find((s) => row[s]) ?? at])?.style, base = `margin: 0; text-indent: 0${look ? `; ${css(look)}` : ''}`;
  if (full.length === 1) return { html: `<p dir="${dir}" style="${esc(`${base}; text-align: ${at}`)}">${text(at) || '<br>'}</p>`, before: 0 };
  // One in the others' letters keeps its own.
  const part = (s: HeadSide) => { const t = text(s), own = row[s]?.style; return t && own && look && css(own) !== css(look) ? `<span style="${esc(css(own))}">${t}</span>` : t; };
  const tab = '<span style="white-space: pre">&#9;</span>', stops = `${+(room / 2).toFixed(2)}px center, ${+room.toFixed(2)}px end`;
  return { html: `<p dir="${dir}" style="${esc(`${base}; text-align: start; --pagehtml-tab-stops: ${stops}`)}">${order.map(part).join(tab)}</p>`, before: order.indexOf(at) };
}

export interface HeadCell { side: HeadSide; start: number; end: number }
export const headOrder = (dir: 'ltr' | 'rtl'): HeadSide[] => (dir === 'rtl' ? ['right', 'center', 'left'] : ['left', 'center', 'right']);
/** The other way: what stands at each side of the first line of a head, as `headLine` writes it and as Word does. Null: no such line. */
export function headCells(b: Block | undefined): HeadCell[] | null {
  if (!b?.runs || b.cell || b.text.includes('\n') && b.text !== '\n') return null;
  const text = b.text === '\n' ? '' : b.text, parts = text.split('\t'), order = headOrder(b.dir), align = b.format?.align;
  if (parts.length > 3) return null;
  if (parts.length === 1) return [{ side: align === 'center' ? 'center' : order[align === 'end' ? 2 : 0], start: 0, end: text.length }];
  let at = 0;
  return parts.map((t, i) => { const c = { side: order[i], start: at, end: at + t.length }; at = c.end + 1; return c; });
}

/** The small document: a page as wide as the room the head has, with nothing in its margins. `name`: null for a new one, which starts with `line`. */
export function headFile(doc: Doc, name: string | null, room: number, dir: 'ltr' | 'rtl', nodesOf: (top: Node) => Map<string, Node>, line = `<p dir="${dir}"><br></p>`): string {
  const top = htmlOf(doc), body = find(top, (n) => n.tagName === 'body')!, el = name === null ? undefined : nodesOf(top).get(name);
  const margin = 24, page = `@page { size: ${+(room + 2 * margin).toFixed(3)}px 1200px; margin: ${margin}px; }`;
  let said = false;
  const styles = (n: Node) => {
    if (ownSheet(n)) {
      const t = (n.childNodes?.[0] as { value?: string } | undefined);
      if (!t?.value) return;
      let css = t.value;
      for (const r of topRules(css).reverse()) if (/^@(page|supports)\b/i.test(r.prelude)) { const from = css.lastIndexOf('@', r.open); css = css.slice(0, from) + css.slice(r.close + 1); }
      t.value = said ? css : `\n${page}${css}`;
      said = true;
    }
    for (const c of (n.childNodes ?? []) as Node[]) styles(c);
  };
  styles(top);
  const style = [attr(el ?? body, 'style')?.replace(/position\s*:[^;]*;?/g, '').trim().replace(/;$/, ''), 'position: static'].filter(Boolean).join('; ');
  const had = el ? serialize(el as never) : line;
  const wrapper = `<div id="${ID}"${el && attr(el, 'class') ? ` class="${attr(el, 'class')!.replace(/"/g, '&quot;')}"` : ''}${el && attr(el, 'dir') ? ` dir="${attr(el, 'dir')}"` : ''} style="${(el ? style : 'position: static').replace(/"/g, '&quot;')}">${had}</div>`;
  body.childNodes = parseFragment(wrapper).childNodes as unknown as Node[];
  for (const n of body.childNodes as Node[]) n.parentNode = body;
  const head = find(top, (n) => n.tagName === 'head');
  if (!said && head) { const x = parseFragment(`<style>${page}</style>`).childNodes as unknown as Node[]; for (const n of x) { n.parentNode = head; (head.childNodes ??= []).push(n); } }
  return `<!DOCTYPE html>\n${serializeOuter(top as never)}`;
}

/** What was written in the small document, for the element. */
export function headContent(small: Doc): string {
  const top = htmlOf(small), body = find(top, (n) => n.tagName === 'body')!;
  return ((body.childNodes ?? []) as Node[]).map((n) => (n.tagName && attr(n, 'id') === ID ? serialize(n as never) : serializeOuter(n as never))).join('').trim();
}

/** What a running head holds with other words behind the page: `box` is their element, null for none. */
export function withWatermark(html: string, box: string | null): string {
  const top = parseFragment(html) as unknown as Node, mark = (n: Node) => n.tagName === 'div' && /position\s*:\s*absolute/.test(attr(n, 'style') ?? '') && /z-index\s*:\s*-/.test(attr(n, 'style')!) && /--pagehtml-place-x\s*:\s*margin center/.test(attr(n, 'style')!);
  top.childNodes = ((top.childNodes ?? []) as Node[]).filter((n) => !mark(n));
  const rest = serialize(top as never);
  return box === null ? rest : box + (rest.trim() || '<p style="margin: 0; font-size: 1px; line-height: 1px"><br></p>');
}

/** What a running head holds, with its numbers of pages in another form, or with the string `chapter` before each number of a page: null for
    none. `ours`: the strings that are numbers of chapters, which go. */
export function withNumbers(html: string, to: { style?: (what: 'page' | 'pages') => CounterStyle; chapter?: string | null; ours?: ReadonlySet<string> }): string {
  const top = parseFragment(html) as unknown as Node;
  const walk = (n: Node) => {
    n.childNodes = ((n.childNodes ?? []) as Node[]).flatMap((c) => {
      const css = attr(c, 'style') ?? '', page = /(?:^|;)\s*content:\s*counter\((page|pages)\b/.exec(css)?.[1] as 'page' | 'pages' | undefined, string = /(?:^|;)\s*content:\s*string\(\s*([^\s,)]+)/.exec(css)?.[1];
      if (to.chapter !== undefined && string !== undefined && to.ours?.has(string)) return [];
      if (!page) { walk(c); return [c]; }
      if (to.style) c.attrs!.find((a) => a.name === 'style')!.value = css.replace(/((?:^|;)\s*content:\s*)counter\([^)]*\)/, (_all, before: string) => before + refCss({ target: '', style: to.style!(page), what: page === 'page' ? 'here' : 'all' }));
      if (!to.chapter || page !== 'page') return [c];
      const said = (parseFragment(`<span style="${refWrap({ target: to.chapter, style: 'decimal', what: 'string', which: 'first' }).attrs.find((a) => a.name === 'style')!.value}">1</span>`) as unknown as Node).childNodes![0] as Node;
      return [said, c];
    });
  };
  walk(top);
  return serialize(top as never);
}

/** The element of a running head, with other content; a new one, with its rules, when there is none of that name; null takes it out. */
export function putHead(top: Node, nodes: Map<string, Node>, name: string, html: string | null): void {
  const body = find(top, (n) => n.tagName === 'body')!, el = nodes.get(name);
  const into = (n: Node, html: string) => { n.childNodes = parseFragment(html).childNodes as unknown as Node[]; for (const c of n.childNodes as Node[]) c.parentNode = n; };
  if (html === null) { if (el?.parentNode) el.parentNode.childNodes = el.parentNode.childNodes!.filter((n) => n !== el); return; }
  if (el) { into(el, html); return; }
  const x = parseFragment(`<div class="${name}"></div>\n`).childNodes as unknown as Node[];
  into(x[0], html);
  for (const n of x) n.parentNode = body;
  body.childNodes = [...x, ...(body.childNodes ?? [])];
  const css = `\n.${name} { position: running(${name}); }\n@supports not (position: running(x)) { .${name} { display: none; } }\n`;
  const style = find(top, (n) => ownSheet(n)), text = style?.childNodes?.[0] as { value?: string } | undefined;
  if (text) text.value = `${text.value ?? ''}${css}`;
  else { const head = find(top, (n) => n.tagName === 'head')!, s = parseFragment(`<style>${css}</style>`).childNodes as unknown as Node[]; for (const n of s) { n.parentNode = head; (head.childNodes ??= []).push(n); } }
}
