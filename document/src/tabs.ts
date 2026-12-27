// Tabs and counters: the values of their
// properties, and the numbers of a document. A counter is one for the whole document
// (`counter-reset` stands on `body` alone), so a marker is what the blocks before it did.
import type { Block, BlockCounters, Doc, MarkerPart, TabStop } from './model';
import { COUNTER_STYLES, formatCounter, parseLen, type CounterStyle } from './page';

export interface CounterOp { name: string; n: number }

/** What fills the way to a stop: this character, over and over. */
export const LEADER: Record<NonNullable<TabStop['leader']>, string> = { dotted: '.', dashed: '-', solid: '_' };

const ALIGN: Record<string, TabStop['align']> = { start: 'start', center: 'center', end: 'end', decimal: 'decimal' };

/** `--pagehtml-tab-stops`: `none`, or stops with a comma between them, each a length, where the text stands on it, and what fills the way to it. In order. Null: not that. */
export function parseTabStops(v: string): TabStop[] | null {
  if (v.trim() === 'none') return [];
  const out: TabStop[] = [];
  for (const one of v.split(',')) {
    const [len, ...words] = one.trim().toLowerCase().split(/\s+/);
    const at = len ? parseLen(len) : null;
    if (at === null || (at !== 0 && /^-?[\d.]+$/.test(len))) return null;
    const stop: TabStop = { at, align: 'start' };
    for (const w of words) {
      if (w in ALIGN) stop.align = ALIGN[w];
      else if (w === 'dotted' || w === 'dashed' || w === 'solid') stop.leader = w;
      else return null;
    }
    out.push(stop);
  }
  return out.sort((a, b) => a.at - b.at);
}

/**
 * `--pagehtml-column-widths`: `none`, or the width of each column and the gap after it, in turns (one
 * number less than twice the columns), each a length; a column has a width. Undefined: not that.
 */
export function parseColumnWidths(v: string): number[] | null | undefined {
  if (v.trim() === 'none') return null;
  const parts = v.trim().toLowerCase().split(/\s+/), out = parts.map((p) => (p !== '0' && /^-?[\d.]+$/.test(p) ? null : parseLen(p)));
  return out.length > 2 && out.length % 2 === 1 && out.every((n, k) => n !== null && (k % 2 ? n >= 0 : n > 0)) ? (out as number[]) : undefined;
}

export const tabStopsCss = (stops: readonly TabStop[], len: (px: number) => string): string =>
  (stops.length ? stops.map((s) => `${len(s.at)}${s.align === 'start' ? '' : ` ${s.align}`}${s.leader ? ` ${s.leader}` : ''}`).join(', ') : 'none');

/** `counter-reset`, `counter-increment` and `counter-set`: names, each with a number. Null: not that. */
export function parseCounters(v: string, missing: number): CounterOp[] | null {
  if (v === 'none') return [];
  const out: CounterOp[] = [];
  for (const t of v.split(/\s+/)) {
    if (/^-?\d+$/.test(t)) { const last = out[out.length - 1]; if (!last || !Number.isNaN(last.n)) return null; last.n = +t; }
    else if (/^-?[_a-z\u{b7}-\u{10ffff}][\w\u{b7}-\u{10ffff}-]*$/iu.test(t)) out.push({ name: t, n: NaN });
    else return null;
  }
  for (const o of out) if (Number.isNaN(o.n)) o.n = missing;
  return out;
}

/** `content` of `::marker`: strings and counter()s. Null: something else. */
export function parseMarker(v: string): MarkerPart[] | null {
  const out: MarkerPart[] = [];
  let i = 0;
  const re = /\s*(?:"((?:[^"\\]|\\[\s\S])*)"|'((?:[^'\\]|\\[\s\S])*)'|counter\(\s*([^\s,()]+)\s*(?:,\s*([\w-]+)\s*)?\))\s*/iuy;
  for (re.lastIndex = 0; i < v.length; i = re.lastIndex) {
    const m = re.exec(v);
    if (!m) return null;
    if (m[3] === undefined) { out.push({ text: (m[1] ?? m[2]).replace(/\\(?:([0-9a-f]{1,6})\s?|\n|([\s\S]))/gi, (_, h: string | undefined, c: string | undefined) => (h ? String.fromCodePoint(parseInt(h, 16) || 0xfffd) : c ?? '')) }); continue; }
    const style = m[4]?.toLowerCase() ?? 'decimal';
    if (!COUNTER_STYLES.has(style)) return null;
    out.push({ counter: m[3], style: style.replace('latin', 'alpha') as CounterStyle });
  }
  return out;
}

export const markerCss = (parts: readonly MarkerPart[]): string =>
  parts.map((p) => ('text' in p ? `"${p.text.replace(/["\\]/g, '\\$&').replace(/[\u0000-\u001f]/g, (c) => `\\${c.charCodeAt(0).toString(16)} `)}"` : `counter(${p.counter}${p.style === 'decimal' ? '' : `, ${p.style}`})`)).join(' ') || '""';

/** The numbers so far, as the blocks are gone over in order. */
export class Counters {
  private readonly now: Map<string, number>;
  constructor(start?: ReadonlyMap<string, number>, private readonly clean = false) { this.now = new Map(start); }

  value(name: string): number { return this.now.get(name) ?? 0; }

  /** Count a block, and what its marker says: its text, and the space or tab after it. */
  next(c: BlockCounters): { text: string; tail: string } | undefined {
    for (const o of c.ops) this.now.set(o.name, (o.set ? 0 : this.now.get(o.name) ?? 0) + o.n);
    if (!c.parts) return undefined;
    const all = c.parts.map((p) => ('text' in p ? p.text : formatCounter(p.counter === 'list-item' ? c.item ?? 0 : this.now.get(p.counter) ?? 0, p.style, this.clean))).join('');
    const text = all.replace(/[ \t]+$/, '');
    return { text, tail: all.slice(text.length) };
  }
}

/** What a marker gives a block's format. */
export function markerOf(m: { text: string; tail: string } | undefined): { marker?: string; markerTail?: string } {
  return m && (m.text || m.tail) ? { marker: m.text, ...(m.tail === ' ' ? {} : { markerTail: m.tail }) } : {};
}

/**
 * The numbers of the document over again, after an edit put a numbered paragraph in, took
 * one out or changed one. Returns the blocks whose number is another. Cheap: a file with
 * no counters is one look at each block.
 */
export function renumber(doc: Doc, start?: ReadonlyMap<string, number>, clean = false): number[] {
  const out: number[] = [];
  let counters: Counters | undefined;
  for (const b of doc.blocks as Block[]) {
    const c = b.format?.counters;
    if (!c) continue;
    counters ??= new Counters(start, clean);
    const m = markerOf(counters.next(c));
    if (!c.parts || (m.marker === b.format!.marker && m.markerTail === b.format!.markerTail)) continue;
    const { marker: _m, markerTail: _t, ...rest } = b.format!;
    b.format = { ...rest, ...m };
    b.version++;
    out.push(b.id);
  }
  return out;
}

