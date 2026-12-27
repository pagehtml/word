// Word's numbers in the format: an `ol` where its own numbers are Word's, and
// otherwise counters, one for each level of a list, and a marker made of them. The counters
// are run here as a reader of the file runs them, and where they come out other than Word's
// (a list that starts over, a paragraph that is counted and is not here) the paragraph sets them.
import { formatCounter, type CounterStyle } from '../../document/src/page';
import type { Decls, Sheet } from './text';
import { formatNumber, listStyle, type Numbering, type NumberPlace } from './word';

type Numbered = NumberPlace & { numId: string; look: Decls; plain: boolean };
type Fact = { number?: Numbered; place: { first: number; align: string } };

/** A CSS string: what could end it, its rule or its sheet is written by its code. */
const string = (t: string) => `"${t.replace(/[\u0000-\u001f"\\\\<>{};]/g, (c) => `\\${c.charCodeAt(0).toString(16)} `)}"`;
const styleOf = (fmt: string): CounterStyle | undefined => (fmt === 'decimal' ? 'decimal' : (listStyle(fmt) as CounterStyle | undefined));
/** The style whose number here is Word's own, if there is one. */
const same = (value: number, fmt: string) => { const s = styleOf(fmt); return s && formatCounter(value, s) === formatNumber(value, fmt) ? s : undefined; };

export interface NumberCss { cls?: string; css: Decls; inside: boolean }

export class Numbers {
  private readonly now = new Map<string, number>();
  private readonly starts = new Map<string, number>();
  private readonly ids = new Map<string, number>();
  /** The levels of each list that stand somewhere, or that a number names. */
  private readonly used = new Map<string, Set<number>>();
  written = 0;

  constructor(private readonly numbering: Numbering, private readonly facts: readonly Fact[], private readonly sheet: Sheet) {
    for (const { number: n } of facts) {
      if (!n || n.plain || !n.parts) continue;
      const u = this.used.get(n.list) ?? this.used.set(n.list, new Set()).get(n.list)!;
      u.add(n.level);
      for (const p of n.parts) if (typeof p !== 'string') u.add(p.level);
    }
  }

  private name(n: Numbered, level: number): string {
    if (!this.ids.has(n.list)) this.ids.set(n.list, this.ids.size + 1);
    const name = `list${this.ids.get(n.list)}-${level + 1}`;
    if (!this.starts.has(name)) { const s = this.numbering.start(n.numId, level) - 1; this.starts.set(name, s); this.now.set(name, s); }
    return name;
  }

  /** The same of a hidden paragraph: the page counts it nowhere, so what it counted is for the next one to say. */
  uncounted(k: number, item: boolean): NumberCss | undefined {
    const now = new Map(this.now), css = this.of(k, item);
    for (const [name, v] of now) this.now.set(name, v);
    return css;
  }
  /** The class of the paragraph of a fact, and what it alone says. In the order they stand in the file. */
  of(k: number, item: boolean): NumberCss | undefined {
    const n = this.facts[k].number;
    if (!n) return undefined;
    // The number of a line in the middle is a part of the line, and is in the middle with it.
    const look = n.look, at = this.facts[k].place, hung = at.first < 0 && at.align !== 'center' && at.align !== 'end';
    const plainly = (css: Decls = {}): NumberCss => ({ ...(Object.keys(look).length ? { cls: this.sheet.marker({}, look) } : {}), css, inside: false });
    if (n.bullet || !n.parts) {
      if (!item) return undefined;
      if (!n.bullet) return { css: { 'list-style-type': 'none' }, inside: false };
      return hung ? plainly() : { cls: this.sheet.marker({ 'list-style-position': 'inside' }, { content: string(`•${n.tail}`), ...look }), css: {}, inside: true };
    }
    const text = (parts: NonNullable<Numbered['parts']>) => parts.map((p) => (typeof p === 'string' ? p : formatNumber(p.value, p.fmt))).join('');
    if (n.plain) {
      const own = n.parts[0] as { value: number; fmt: string }, style = same(own.value, own.fmt);
      if (item && style && hung) return plainly();
      if (!item || !style) this.written++;
      const content = item && style ? `counter(list-item${style === 'decimal' ? '' : `, ${style}`}) ${string(`.${n.tail}`)}` : string(text(n.parts) + (hung && item ? ' ' : n.tail));
      return hung && item ? { cls: this.sheet.marker({ 'list-style-position': 'outside' }, { content, ...look }), css: {}, inside: false }
        : { cls: this.sheet.marker({ ...(item ? {} : { display: 'list-item' }), 'list-style-position': 'inside' }, { content, ...look }), css: {}, inside: true };
    }
    const own = this.name(n, n.level), over: [string, number][] = [];
    for (const d of [...this.used.get(n.list)!].sort((a, b) => a - b)) if (this.numbering.restarts(n.numId, d, n.level)) { const name = this.name(n, d); over.push([name, this.starts.get(name)!]); }
    this.now.set(own, this.now.get(own)! + 1);
    for (const [name, v] of over) this.now.set(name, v);
    // Every number it draws, and its own count, as Word has them.
    const fix = new Map<string, number>();
    for (const [level, value] of [[n.level, n.count], ...n.parts.flatMap((p) => (typeof p === 'string' ? [] : [[p.level, p.value]]))]) {
      const name = this.name(n, level);
      if (this.now.get(name) !== value) { fix.set(name, value); this.now.set(name, value); }
    }
    const sets = (list: [string, number][]) => list.map(([name, v]) => `${name}${v ? ` ${v}` : ''}`).join(' ');
    const drawn = n.parts.map((p) => {
      if (typeof p === 'string') return string(p);
      const s = same(p.value, p.fmt);
      return s && `counter(${this.name(n, p.level)}${s === 'decimal' ? '' : `, ${s}`})`;
    });
    const known = !drawn.includes(undefined);
    if (!known) this.written++;
    const content = known ? [...drawn, ...(n.tail ? [string(n.tail)] : [])].join(' ') : string(text(n.parts) + n.tail);
    return {
      cls: this.sheet.marker({ display: 'list-item', 'list-style-position': 'inside', 'counter-increment': own, ...(over.length ? { 'counter-set': sets(over) } : {}) }, { content, ...look }),
      css: fix.size ? { 'counter-set': sets([...over.filter(([name]) => !fix.has(name)), ...fix]) } : {},
      inside: true,
    };
  }

  /** The number of a heading without the words around it, as `string-set` says it: a chapter's, before the number of the page. */
  chapter(n: Numbered): string | undefined {
    if (!n.parts || n.plain) return undefined;
    const is = (p: (typeof n.parts)[number]) => typeof p !== 'string', from = n.parts.findIndex(is), to = n.parts.length - [...n.parts].reverse().findIndex(is);
    if (from < 0) return undefined;
    const said = n.parts.slice(from, to).map((p) => { if (typeof p === 'string') return string(p); const s = same(p.value, p.fmt); return s && `counter(${this.name(n, p.level)}${s === 'decimal' ? '' : `, ${s}`})`; });
    return said.includes(undefined) ? undefined : said.join(' ');
  }

  /** Where the counters start: before the first of each level. */
  reset(): Decls {
    return this.starts.size ? { 'counter-reset': [...this.starts].map(([name, v]) => `${name}${v ? ` ${v}` : ''}`).join(' ') } : {};
  }
}

/** The numbers of the lists an `ol` counts: in what letters, where one starts, and an item whose number is not the next. `data-n` is Word's count, `data-lf` its letters. */
export function olNumbers(html: string): string {
  const lists: { n: number; ol: boolean; style: string | undefined; first: boolean; at: number }[] = [];
  const out: string[] = [];
  let from = 0;
  for (const m of html.matchAll(/<(\/?)(ol|ul|li)((?: [^>]*)?)>/g)) {
    const [all, end, tag, attrs] = m, top = lists[lists.length - 1];
    out.push(html.slice(from, m.index));
    from = m.index + all.length;
    if (tag !== 'li') {
      if (end) lists.pop(); else lists.push({ n: 0, ol: tag === 'ol', style: / style="list-style-type:([\w-]+)"/.exec(attrs)?.[1], first: true, at: out.length });
      out.push(all);
      continue;
    }
    if (end || !top || / style="display: none"/.test(attrs)) { out.push(all.replace(/ data-(?:lf|n)="[^"]*"/g, '')); continue; }
    const n = / data-n="(\d+)"/.exec(attrs)?.[1], style = / data-lf="([^"]+)"/.exec(attrs)?.[1];
    let own = attrs.replace(/ data-(?:lf|n)="[^"]*"/g, '');
    if (top.ol) {
      // The first item says how the list is numbered.
      if (top.first && style) { top.style = style; out[top.at] = `<ol style="list-style-type:${style}">`; }
      if (n !== undefined && +n !== top.n + 1) {
        if (top.first) out[top.at] = out[top.at].replace('<ol', `<ol start="${n}"`);
        else own += ` value="${n}"`;
        top.n = +n;
      } else top.n++;
      if (n !== undefined && style !== top.style && !own.includes(' style="')) own += ` style="list-style-type:${style ?? 'decimal'}"`;
    }
    top.first = false;
    out.push(`<li${own}>`);
  }
  out.push(html.slice(from));
  return out.join('');
}
