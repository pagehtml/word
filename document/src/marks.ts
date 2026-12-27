// Text that a tool of the document reads or writes: a place for the index,
// a citation, the name of the file, a sum in a table, a field of a merge. Each is a `span`
// whose attributes say what it is, and whose text is what was last worked out.
import type { Block, Doc, InlineStyle, Wrap } from './model';

export type MarkKind = 'index' | 'cite' | 'file' | 'formula' | 'merge';
/** What each says beside its own value. */
const MORE: Record<MarkKind, string[]> = { index: ['data-pagehtml-index-see'], cite: ['data-pagehtml-cite-style'], file: [], formula: ['data-pagehtml-formula-format'], merge: [] };
export const MARK_ATTRS = (Object.keys(MORE) as MarkKind[]).flatMap((k) => [`data-pagehtml-${k}`, ...MORE[k]]);

export interface TextMark { kind: MarkKind; value: string; /** `data-pagehtml-index-see`, `data-pagehtml-cite-style` or `data-pagehtml-formula-format`. */ more?: string }
const kindOf = (w: Wrap): MarkKind | undefined => (w.tag === 'span' ? (Object.keys(MORE) as MarkKind[]).find((k) => w.attrs.some((a) => a.name === `data-pagehtml-${k}`)) : undefined);
const read = (w: Wrap, kind: MarkKind): TextMark => {
  const at = (n: string) => w.attrs.find((a) => a.name === n)?.value, more = MORE[kind][0] && at(MORE[kind][0]);
  return { kind, value: at(`data-pagehtml-${kind}`)!, ...(more ? { more } : {}) };
};
/** The marks around a text, from the outside in. */
export const textMarksOf = (s: InlineStyle | undefined): TextMark[] => (s?.wrap ?? []).flatMap((w) => { const k = kindOf(w); return k ? [read(w, k)] : []; });
export const textMarkOf = (s: InlineStyle | undefined, kind: MarkKind): TextMark | undefined => { const w = s?.wrap?.find((x) => kindOf(x) === kind); return w && read(w, kind); };
export const isTextMark = (w: Wrap): boolean => kindOf(w) !== undefined;
export const markAttrs = (m: TextMark): [string, string][] => [[`data-pagehtml-${m.kind}`, m.value], ...(m.more && MORE[m.kind][0] ? [[MORE[m.kind][0], m.more] as [string, string]] : [])];
export const textMarkWrap = (m: TextMark): Wrap => ({ tag: 'span', attrs: markAttrs(m).map(([name, value]) => ({ name, value })) });
/** The same look with another mark of its kind in the place of this one, or with none; `was` missing: one more, inside the others. */
export function withTextMark(doc: Doc, s: InlineStyle, was: TextMark | null, now: TextMark | null): InlineStyle {
  const wrap = [...(s.wrap ?? [])], at = was ? wrap.findIndex((w) => { const k = kindOf(w); return k === was.kind && same(read(w, k), was); }) : -1;
  if (was && at < 0) return s;
  if (at >= 0) wrap.splice(at, 1, ...(now ? [textMarkWrap(now)] : [])); else if (now) wrap.push(textMarkWrap(now));
  return doc.style({ ...s, wrap: wrap.length ? wrap : undefined });
}
export const same = (a: TextMark, b: TextMark): boolean => a.kind === b.kind && a.value === b.value && a.more === b.more;

/** Where a text links to. */
export const hrefIn = (s: InlineStyle | undefined): string | undefined => { const v = s?.wrap?.find((w) => w.tag === 'a')?.attrs.find((a) => a.name === 'href')?.value; return v === undefined ? v : addressOf(v); };
/** An address as a browser reads it (link-target): no tab or end of a line anywhere, no white space at its ends. */
export const addressOf = (v: string): string => v.replace(/[\t\n\r]/g, '').replace(/^[\u0000-\u0020]+|[\u0000-\u0020]+$/g, '');
export const isCallWrap = (s: InlineStyle | undefined): boolean => !!s?.wrap?.some((w) => w.tag === 'a' && w.attrs.some((a) => a.name === 'role' && a.value === 'doc-noteref'));

export interface MarkPlace { mark: TextMark; block: number; start: number; end: number; text: string }
/** The marks of a kind in a paragraph, each from end to end. */
export function marksIn(b: Block, kind: MarkKind): MarkPlace[] {
  const out: MarkPlace[] = [];
  let open: MarkPlace[] = [];
  for (const r of b.runs ?? []) {
    if (r.end <= r.start) continue;
    const here = textMarksOf(r.style).filter((m) => m.kind === kind), next: MarkPlace[] = [];
    for (const mark of here) {
      const on = open.find((p) => same(p.mark, mark) && p.end === r.start && !next.includes(p));
      if (on) { on.end = r.end; on.text = b.text.slice(on.start, r.end); next.push(on); } else { const p = { mark, block: b.id, start: r.start, end: r.end, text: b.text.slice(r.start, r.end) }; out.push(p); next.push(p); }
    }
    open = next;
  }
  return out;
}
export const marksOf = (doc: Doc, kind: MarkKind): MarkPlace[] => doc.blocks.flatMap((b) => marksIn(b, kind));

/** What a name of the file says: `name`, without what comes after the dot; `full`, with it. */
export const fileText = (name: string, what: string): string => (what === 'full' ? (/\.[a-z0-9]{2,5}$/i.test(name) ? name : `${name}.html`) : name.replace(/\.(?:html?|docx)$/i, ''));
