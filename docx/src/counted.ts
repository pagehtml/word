// Numbers of more than one level on their way to Word: the counters a document counts
// its paragraphs with become a list of Word's, a level for each. Which counters are of one list,
// and which is above which, is in what the paragraphs do: one a paragraph sets after counting its
// own is below it, and one its number names before its own is above.
import { mainTree } from '../../document/src/serialize';
import { type Block, type Doc, type MarkerPart } from '../../document/src/model';
import { type CounterStyle } from '../../document/src/page';
import { say } from '../../document/src/words';
import { esc, over, rPr, runProps } from './look';

/** Word's lists: the xml of each (levels by their number), and of each w:num. */
export class Lists {
  readonly abstracts: Map<number, string>[] = [];
  readonly nums: string[] = [];
  /** A list with an instance of it. Both numbers count from here. */
  add(): { abstract: number; num: number } {
    this.abstracts.push(new Map());
    return { abstract: this.abstracts.length - 1, num: this.instance(this.abstracts.length - 1) };
  }
  instance(abstract: number, inside = ''): number {
    this.nums.push(`<w:abstractNumId w:val="${abstract}"/>${inside}`);
    return this.nums.length;
  }
  get xml(): string {
    return this.abstracts.map((x, k) => `<w:abstractNum w:abstractNumId="${k}"><w:multiLevelType w:val="multilevel"/>${[...x].sort((a, b) => a[0] - b[0]).map((l) => l[1]).join('')}</w:abstractNum>`).join('')
      + this.nums.map((x, k) => `<w:num w:numId="${k + 1}">${x}</w:num>`).join('');
  }
}

export interface LevelText { level: number; start: number; fmt: string; text: string; tail: string; look?: string; legal?: boolean; never?: boolean; ind?: string }
/** One level of a list. `tail`: what is between the number and the text. */
export const levelXml = (l: LevelText) =>
  `<w:lvl w:ilvl="${l.level}"><w:start w:val="${Math.max(0, l.start)}"/><w:numFmt w:val="${l.fmt}"/>${l.never ? '<w:lvlRestart w:val="0"/>' : ''}${l.legal ? '<w:isLgl/>' : ''}${l.tail.endsWith('\t') ? '' : `<w:suff w:val="${l.tail ? 'space' : 'nothing'}"/>`}<w:lvlText w:val="${esc(l.text)}"/><w:lvlJc w:val="left"/>${l.ind ?? ''}${l.look ?? ''}</w:lvl>`;

/** How the number looks where it is not as its paragraph is. */
export function markerLook(b: Block, font: (chain: string[]) => string): string {
  const s = b.format!.markerStyle;
  if (!s) return '';
  const base = b.format!.base, { shd: _, ...all } = runProps(s, font(s.fontFamily));
  return rPr(over(all, runProps(base, font(base.fontFamily))));
}

const numPr = (level: number, num: number) => `<w:numPr><w:ilvl w:val="${level}"/><w:numId w:val="${num}"/></w:numPr>`;
/** The text of a marker without the space or tab at its end, which Word has apart. */
export const partsOf = (b: Block): MarkerPart[] => {
  const parts = [...(b.format!.counters?.parts ?? [])], last = parts[parts.length - 1];
  if (last && 'text' in last) parts[parts.length - 1] = { text: last.text.replace(/[ \t]+$/, '') };
  return parts;
};

interface Family { names: string[]; level: Map<string, number>; styles: Map<string, CounterStyle>; never: Set<string>; list?: { abstract: number; num: number }; now: (number | undefined)[]; written: Map<number, string>; variants: Map<string, number> }

export class Counted {
  private readonly families = new Map<string, Family>();
  private readonly own = new Map<Block, string>();
  /** The counters each block's number names, and its own, as the file has them. */
  private readonly values = new Map<Block, Map<string, number>>();
  private readonly texts = new Map<string, number>();
  private readonly starts: ReadonlyMap<string, number>;

  constructor(private readonly doc: Doc, private readonly lists: Lists, private readonly fmt: Record<string, string>, private readonly font: (chain: string[]) => string, private readonly bump: (what: string) => void) {
    this.starts = mainTree(doc)?.counters ?? new Map();
    const now = new Map(this.starts), up = new Map<string, string>(), above = new Map<string, Set<string>>();
    const root = (x: string): string => { let r = x; while (up.get(r) !== undefined && up.get(r) !== r) r = up.get(r)!; return r; };
    const join = (a: string, b: string) => { up.set(a, up.get(a) ?? a); up.set(b, up.get(b) ?? b); const x = root(a), y = root(b); if (x !== y) up.set(y, x); };
    const over = (a: string, b: string) => { join(a, b); (above.get(b) ?? above.set(b, new Set()).get(b)!).add(a); };
    const styles = new Map<string, CounterStyle>(), restarted = new Set<string>();
    for (const b of doc.blocks) {
      const c = b.format?.counters;
      if (!c) continue;
      for (const o of c.ops) now.set(o.name, (o.set ? 0 : now.get(o.name) ?? 0) + o.n);
      const own = c.ops.find((o) => !o.set && o.n === 1)?.name;
      if (!c.parts || !own) continue;
      const named = c.parts.flatMap((p) => ('counter' in p && p.counter !== 'list-item' ? [p] : []));
      this.own.set(b, own);
      join(own, own);
      for (const p of named) { if (p.counter !== own) over(p.counter, own); else if (!styles.has(own)) styles.set(own, p.style); }
      for (const o of c.ops) if (o.set && o.name !== own && !named.some((p) => p.counter === o.name)) { over(own, o.name); restarted.add(o.name); }
      this.values.set(b, new Map([own, ...named.map((p) => p.counter)].map((n) => [n, now.get(n) ?? 0])));
    }
    const groups = new Map<string, string[]>();
    for (const n of up.keys()) groups.set(root(n), [...(groups.get(root(n)) ?? []), n]);
    for (const names of groups.values()) {
      // A level is as deep as the longest way down to it.
      const deep = new Map<string, number>(), depth = (n: string, seen: string[]): number => {
        if (deep.has(n)) return deep.get(n)!;
        const d = Math.max(-1, ...[...(above.get(n) ?? [])].filter((x) => !seen.includes(x)).map((x) => depth(x, [...seen, n]))) + 1;
        deep.set(n, d);
        return d;
      };
      const order = names.map((n) => [n, depth(n, [])] as const).sort((a, b) => a[1] - b[1]).map(([n]) => n);
      if (order.length > 9) continue;
      const f: Family = { names: order, level: new Map(order.map((n, k) => [n, k])), styles, never: new Set(order.filter((n, k) => k > 0 && !restarted.has(n))), now: [], written: new Map(), variants: new Map() };
      for (const n of order) this.families.set(n, f);
    }
  }

  private startOf(name: string) { return (this.starts.get(name) ?? 0) + 1; }

  /** The number of a paragraph, in Word's terms; nothing for one an `ol` or `ul` counts. */
  of(b: Block): string | null {
    const c = b.format?.counters;
    if (!c?.parts || !b.format!.marker) return null;
    const own = this.own.get(b), f = own === undefined ? undefined : this.families.get(own), tail = b.format!.markerTail ?? ' ', look = markerLook(b, this.font);
    if (!own || !f) return c.parts.some((p) => 'counter' in p && p.counter === 'list-item') ? null : this.plain(b.format!.marker, tail, look);
    const level = f.level.get(own)!, parts = partsOf(b);
    const styleOf = (n: string) => f.styles.get(n) ?? 'decimal';
    const named = parts.flatMap((p) => ('counter' in p ? [p] : []));
    const legal = named.some((p) => p.style !== styleOf(p.counter)) && named.every((p) => p.style === 'decimal');
    const text = parts.map((p) => ('text' in p ? p.text : `%${(f.level.get(p.counter) ?? 0) + 1}`)).join('');
    const xml = levelXml({ level, start: this.startOf(own), fmt: this.fmt[styleOf(own)] ?? 'decimal', text, tail, look, legal, never: f.never.has(own) });
    f.list ??= this.lists.add();
    const levels = this.lists.abstracts[f.list.abstract];
    // A level its number names and no paragraph is on has to be there, for how it counts.
    for (const p of named) { const k = f.level.get(p.counter); if (k !== undefined && !levels.has(k)) levels.set(k, levelXml({ level: k, start: this.startOf(p.counter), fmt: this.fmt[styleOf(p.counter)] ?? 'decimal', text: `%${k + 1}`, tail: '\t' })); }
    if (!f.written.has(level)) { f.written.set(level, xml); levels.set(level, xml); }
    let num = f.list.num;
    if (f.written.get(level) !== xml) {
      const key = `${level}|${xml}`;
      num = f.variants.get(key) ?? this.lists.instance(f.list.abstract, `<w:lvlOverride w:ilvl="${level}">${xml}</w:lvlOverride>`);
      f.variants.set(key, num);
    }
    // Word's own count, and where the file's is another: the list starts there over.
    const want = this.values.get(b)!, next = (f.now[level] ?? this.startOf(own) - 1) + 1, value = want.get(own)!;
    if (next !== value) num = this.lists.instance(f.list.abstract, `<w:lvlOverride w:ilvl="${level}"><w:startOverride w:val="${Math.max(0, value)}"/>${f.written.get(level) !== xml ? xml : ''}</w:lvlOverride>`);
    f.now[level] = value;
    for (let k = level + 1; k < f.names.length; k++) if (!f.never.has(f.names[k])) f.now[k] = undefined;
    if (named.some((p) => p.counter !== own && (f.now[f.level.get(p.counter) ?? 0] ?? this.startOf(p.counter)) !== want.get(p.counter))) this.bump(say('mark.other-number'));
    return numPr(level, num);
  }

  /** An item that has no number. */
  bare(level: number): string {
    this.none ??= this.lists.add();
    const levels = this.lists.abstracts[this.none.abstract];
    if (!levels.has(level)) levels.set(level, levelXml({ level, start: 1, fmt: 'none', text: '', tail: '' }));
    return numPr(level, this.none.num);
  }
  private none?: { abstract: number; num: number };

  /** A number that is only text. */
  private plain(text: string, tail: string, look: string): string {
    const xml = levelXml({ level: 0, start: 1, fmt: 'decimal', text, tail, look });
    let num = this.texts.get(xml);
    if (!num) { const l = this.lists.add(); this.lists.abstracts[l.abstract].set(0, xml); this.texts.set(xml, (num = l.num)); }
    return numPr(0, num);
  }
}
