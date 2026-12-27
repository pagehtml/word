// Lists made and left by an edit. A list item is a paragraph that says so
// (Block.list): the lists of the file are elements around its paragraphs, and an edit takes
// a paragraph out of one, or puts one in, without a tree to move. The writer (serialize.ts)
// writes such a paragraph where it stands, between signs; here the signs become elements: the
// lists around it close before it and go on after it, with their numbers, and items of one
// kind that follow one another are one list.
import type { ListMark } from './model';

// Noncharacters: never in a file's text.
export const OUT = '\ufdd0', IN = '\ufdd1', END = '\ufdd3', KIND = '\ufdd4', KIND_END = '\ufdd5';

export const kindOf = (l: Pick<ListMark, 'tag' | 'type' | 'dir'>) => `${l.tag} ${l.type} ${l.dir}`;

/** The element of a list an edit made. Its room at the start is for the sign of an item. */
export const listTag = (kind: string, start?: number) => {
  const [tag, type, dir] = kind.split(' ');
  return `<${tag} dir="${dir}"${start === undefined || start === 1 ? '' : ` start="${start}"`} style="list-style-type: ${type}; margin-block: 0; padding-inline-start: 2em">`;
};

const TOKEN = /<!--[\s\S]*?-->|<(style|script|title|textarea)\b[\s\S]*?<\/\1\s*>|<\/?[a-zA-Z][^\s>/]*(?:"[^"]*"|'[^']*'|[^>"'])*>|[\ufdd0-\ufdd3]|\ufdd4[^\ufdd5]*\ufdd5/g;
const VOID = /^(area|base|br|col|embed|hr|img|input|link|meta|source|track|wbr|param|keygen|!doctype)$/;
const attrOf = (html: string, name: string) => { const m = new RegExp(`\\s${name}="(-?\\d+)"`).exec(html); return m ? +m[1] : undefined; };
const setAttr = (html: string, name: string, value: string) => html.replace(new RegExp(`\\s${name}="[^"]*"`), '').replace(/^<[a-z]+/, (m) => `${m} ${name}="${value}"`);
/** An item that is there to hold what is left of one: it shows no sign. */
const unmarked = (full: string) => { const html = full.replace(/ data-pagehtml-block="[^"]*"/, ''); const s = /\sstyle="([^"]*)"/.exec(html); return s ? html.replace(s[0], ` style="${s[1].replace(/;\s*$/, '')}; list-style-type: none"`) : html.replace(/^<li/, '<li style="list-style-type: none"'); };

interface Open { tag: string; html: string; at: number; /** Of a list: its last number. */ n: number; kind?: string }

interface Shut { open: Open; at: number; depth: number; /** Only notes stand after it: an item goes on in a list of its own, with the next number. */ notes?: boolean }

/** The signs become lists. */
export function withLists(html: string): string {
  if (!html.includes(OUT)) return html.includes(KIND) ? html.replace(/\ufdd4[^\ufdd5]*\ufdd5/g, '') : html;
  const out: string[] = [];
  const stack: Open[] = [];
  /** Lists that closed for a paragraph and go on after it. */
  let held: Open[] = [];
  /** Inside a paragraph between OUT and IN. */
  let inside = false;
  /** The list that closed last, with nothing after it: an item of its kind goes on in it. */
  let shut = null as Shut | null;
  /** The same, around the note one is in. */
  const outer: (Shut | null)[] = [];
  const blank = (from: number) => out.slice(from).every((s) => !s.trim());
  const reopen = () => {
    for (const o of held) {
      const list = o.tag !== 'li';
      const at = out.length;
      const top = stack[stack.length - 1];
      const inner = held[held.indexOf(o) + 1];
      // Its number goes on from where it was; an item that goes on is not counted again.
      out.push(list ? (o.tag === 'ol' && inner?.tag !== 'li' ? setAttr(o.html, 'start', String(o.n + 1)) : o.html) : top?.tag === 'ol' ? setAttr(unmarked(o.html), 'value', String(top.n)) : unmarked(o.html));
      stack.push({ ...o, at });
    }
    held = [];
  };
  const leave = () => {
    // The outermost list around here, not past a cell or a note.
    let k = stack.length;
    for (let i = stack.length - 1; i >= 0 && !/^(td|th|aside|body|endnote)$/.test(stack[i].tag); i--) if (/^[ou]l$/.test(stack[i].tag)) k = i;
    held = [...stack.splice(k), ...held];
    for (let i = held.length - 1; i >= 0; i--) {
      const o = held[i];
      if (o.at < 0) continue;
      if (blank(o.at + 1)) {
        // Nothing of it is before the paragraph: it only starts after it, and an item was not one.
        for (let j = o.at; j < out.length; j++) if (j === o.at) out[j] = '';
        if (o.tag === 'li' && held[i - 1]) held[i - 1].n--;
      } else out.push(`</${o.tag}>`);
      if (i === 0 && out[out.length - 1] === `</${o.tag}>`) shut = { open: o, at: out.length - 1, depth: stack.length };
      o.at = -1;
    }
  };
  let pos = 0;
  const flow = (text: string) => { if (!text) return; if (text.trim()) { if (held.length && !inside) reopen(); if (!inside) shut = null; } out.push(text); };
  for (const m of html.matchAll(TOKEN)) {
    flow(html.slice(pos, m.index));
    pos = m.index + m[0].length;
    const t = m[0];
    if (t === OUT) { inside = true; leave(); continue; }
    if (t === IN) { inside = false; continue; }
    if (t[0] === KIND) {
      const kind = t.slice(1, -1), top = stack[stack.length - 1];
      if (!inside) { if (top) top.kind = kind; continue; }
      // An item an edit made: in the list before it, or one of its own.
      if (shut?.notes && shut.open.kind === kind && shut.depth === stack.length) {
        // As the one before the note is written: its room at the start is the items'.
        const bare = shut.open.html.replace(/\sid="[^"]*"/, ''), html = kind.startsWith('ol') ? setAttr(bare, 'start', String(shut.open.n + 1)) : bare;
        stack.push({ tag: kind.split(' ')[0], html, at: out.length, n: shut.open.n, kind });
        out.push(html);
      } else if (shut?.open.kind === kind && shut.depth === stack.length && blank(shut.at + 1)) {
        out[shut.at] = '';
        stack.push(shut.open);
      } else { stack.push({ tag: kind.split(' ')[0], html: listTag(kind), at: out.length, n: 0, kind }); out.push(listTag(kind)); }
      shut = null;
      continue;
    }
    if (t === END) {
      const o = stack.pop()!;
      out.push(`</${o.tag}>`);
      shut = { open: o, at: out.length - 1, depth: stack.length };
      continue;
    }
    if (t.startsWith('<!') || m[1]) { if (!t.startsWith('<!') && held.length && !inside) reopen(); out.push(t); continue; }
    let tag = /^<\/?([^\s>/]+)/.exec(t)![1].toLowerCase();
    // The endnotes and each of them are as an aside is, and the list between the two is none of the text's.
    const top = stack[stack.length - 1]?.tag;
    if (t[1] === '/') { if (tag === 'li' && top === 'endnote' || tag === 'section' && top === 'endnotes' || tag === 'ol' && top === 'endlist') tag = top; } else if (tag === 'section' && /\srole="doc-endnotes"/.test(t)) tag = 'endnotes'; else if (tag === 'ol' && top === 'endnotes') tag = 'endlist'; else if (tag === 'li' && top === 'endlist') tag = 'endnote';
    // A note after a list has its own lists, and is not between the items on the page.
    if (/^(aside|endnotes?)$/.test(tag) && !inside && !held.length) {
      if (t[1] !== '/') { outer.push(shut); shut = null; stack.push({ tag, html: t, at: out.length, n: 0 }); } else { stack.pop(); shut = outer.pop() ?? null; if (shut) shut.notes = true; }
      out.push(t);
      continue;
    }
    if (t[1] === '/') {
      // The end of what was held: nothing of it is left to go on.
      if (held.length && !inside) { const o = held.pop()!; if (o.tag !== tag) out.push(t); continue; }
      const o = stack.pop();
      out.push(t);
      if (!inside) shut = o && /^[ou]l$/.test(tag) ? { open: o, at: out.length - 1, depth: stack.length } : null;
      continue;
    }
    if (held.length && !inside) reopen();
    if (!inside) shut = null;
    if (tag === 'li') { const l = stack[stack.length - 1]; if (l) l.n = attrOf(t, 'value') ?? l.n + 1; }
    if (!VOID.test(tag) && !t.endsWith('/>')) stack.push({ tag, html: t, at: out.length, n: (attrOf(t, 'start') ?? 1) - 1 });
    out.push(t);
  }
  flow(html.slice(pos));
  return out.join('');
}
