// Fields: text the document writes by itself. A page number and a reference are
// runs with `ref`, which the layout fills; a date is a `time` element, which only opening
// the file may move.
import { isTextMark } from './marks';
import { mathWords } from './math';
import { isMark, type Doc, type InlineStyle, type Run, type Wrap } from './model';
import { formatCounter, type Prefix } from './page';
import { cleanNumbers, mainTree } from './serialize';
import { Counters, markerCss } from './tabs';

export type Ref = NonNullable<Run['ref']>;
const COUNTER = (s: string) => (s === 'decimal' ? '' : `, ${s}`);
/** What a field says in CSS (`content`). */
export const refCss = (r: Ref): string => (r.what === 'count' ? `counter(${r.target}${COUNTER(r.style)})` : r.what === 'string' ? `string(${r.target}${r.which === 'first' ? '' : `, ${r.which}`})` : r.what === 'text' ? 'target-text(attr(href url))'
  : r.what === 'here' ? `counter(page${COUNTER(r.style)})` : r.what === 'all' ? `counter(pages${COUNTER(r.style)})` : [...(r.prefix ?? []).map((p) => ('text' in p ? markerCss([p]) : `target-counter(attr(href url), ${p.count}${COUNTER(p.style)})`)), `target-counter(attr(href url), page${COUNTER(r.style)})`].join(' '));
/** The element of a field: one that points somewhere is a link. */
export const refWrap = (r: Ref): Wrap => (r.what === 'count' ? { tag: 'span', attrs: [{ name: 'style', value: `${r.same ? '' : r.set !== undefined ? `counter-set: ${r.target} ${r.set}; ` : `counter-increment: ${r.target}; `}content: ${refCss(r)}` }], ref: true } : { tag: r.target && r.what !== 'string' ? 'a' : 'span', attrs: [...(r.target && r.what !== 'string' ? [{ name: 'href', value: `#${r.target}` }] : []), { name: 'style', value: `content: ${refCss(r)}` }], ref: true });

/** What each counter in the text shows now: by block and run, in the text's order. `name`: of this counter alone. */
export function countsOf(doc: Doc, name?: string): { block: number; run: number; name: string; text: string }[] {
  const clean = cleanNumbers(doc), at = new Map<string, number>(), out: { block: number; run: number; name: string; text: string }[] = [];
  for (const b of doc.blocks) {
    if (!b.runs?.some((r) => r.ref?.what === 'count')) continue;
    b.runs.forEach((r, k) => {
      if (r.ref?.what !== 'count') return;
      const { target, style, set, same } = r.ref, n = set ?? (at.get(target) ?? 0) + (same ? 0 : 1);
      at.set(target, n);
      if (!name || name === target) out.push({ block: b.id, run: k, name: target, text: formatCounter(n, style, clean) });
    });
  }
  return out;
}

/** What counters of the document and the words between them say at each of these blocks: a chapter's number before a page's. */
export function countedAt(doc: Doc, asked: { block: number; parts: Prefix }[]): string[] {
  const out = asked.map(() => ''), at = new Map<number, number[]>();
  asked.forEach((a, i) => (at.get(a.block) ?? at.set(a.block, []).get(a.block)!).push(i));
  if (!at.size) return out;
  const clean = cleanNumbers(doc), now = new Counters(mainTree(doc)?.counters);
  for (const b of doc.blocks) {
    if (b.format?.counters) now.next(b.format.counters);
    for (const i of at.get(b.id) ?? []) {
      // Before the first chapter there is no number, and nothing that stands after one.
      const { parts } = asked[i], counts = parts.filter((p) => 'count' in p);
      out[i] = counts.length && !counts.some((p) => 'count' in p && now.value(p.count)) ? '' : parts.map((p) => ('text' in p ? p.text : formatCounter(now.value(p.count), p.style, clean))).join('');
    }
  }
  return out;
}

/** What a reference to the text of a block shows: no numbers of notes, no pictures, one line. */
export function targetText(doc: Doc, block: number): string {
  const b = doc.get(block);
  const text = b.runs?.length ? b.runs.filter((r) => r.note === undefined).map((r) => (r.image ? (r.image.math ? mathWords(r.image.math) : '') : b.text.slice(r.start, r.end))).join('') : b.text;
  return text.replace(/\s+/g, ' ').trim();
}

/** The id of a place to point at, at the beginning of a block or further in it: the one it has, or a new one. */
export function targetAt(doc: Doc, block: number, offset = 0): string {
  const b = doc.get(block), has = b.anchors?.find((a) => a.offset === offset && !isMark(a) && !doc.blocks.some((o) => o.note === a.id));
  if (has) return has.id;
  const used = new Set(doc.blocks.flatMap((o) => (o.anchors ?? []).map((a) => a.id)));
  let n = 1;
  while (used.has(`ref-${n}`)) n++;
  const id = `ref-${n}`;
  const list = (b.anchors ??= []), k = list.findIndex((a) => a.offset >= offset);
  list.splice(k < 0 ? list.length : k, 0, { id, offset });
  const tree = mainTree(doc);
  if (tree) (tree.made ??= new Set()).add(id);
  return id;
}

/** A style with no link, field or date around its text: what a new field stands in, and what is written after it. */
export const outOfField = (doc: Doc, s: InlineStyle): InlineStyle => (s.wrap?.some(isOwn) ? doc.style({ ...s, wrap: s.wrap.filter((w) => !isOwn(w)) }) : s);
/** What says what a text is, and not how it looks. */
export const isOwn = (w: Wrap) => w.tag === 'a' || w.tag === 'time' || !!w.ref || isBox(w) || isTextMark(w) || w.attrs.some((a) => a.name === 'data-pagehtml-field');

// ---- Dates --------------------------------------------------------------------------------

export const DATE_FORMS = ['long', 'weekday', 'short', 'hebrew', 'hebrew-weekday'] as const;
export type DateForm = (typeof DATE_FORMS)[number];
export const isDateForm = (v: string | undefined): v is DateForm => (DATE_FORMS as readonly string[]).includes(v ?? '');

const pad = (n: number) => String(n).padStart(2, '0');
/** The day of a moment on this computer, as `datetime` writes it. */
export const dayOf = (d: Date): string => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
/** A number in Hebrew letters, with its geresh or gershayim. */
const letters = (n: number) => { const s = formatCounter(n, 'hebrew'); return s.length > 1 ? `${s.slice(0, -1)}״${s.slice(-1)}` : `${s}׳`; };

/** A day (`2026-12-23`) as it is written in a text of this language. */
export function dateText(day: string, form: DateForm, lang: string): string {
  const [y, m, d] = day.split('-').map(Number), at = new Date(Date.UTC(y, m - 1, d, 12));
  const say = (o: Intl.DateTimeFormatOptions, l = lang) => { try { return new Intl.DateTimeFormat(l || 'he', { ...o, timeZone: 'UTC' }).format(at); } catch { return new Intl.DateTimeFormat('he', { ...o, timeZone: 'UTC' }).format(at); } };
  if (form === 'short') return say({ dateStyle: 'short' });
  if (form === 'long') return say({ dateStyle: 'long' });
  if (form === 'weekday') return say({ dateStyle: 'full' });
  const parts = new Intl.DateTimeFormat('he-u-ca-hebrew-nu-latn', { day: 'numeric', month: 'long', year: 'numeric', timeZone: 'UTC' }).formatToParts(at);
  const part = (t: string) => parts.find((p) => p.type === t)!.value;
  const text = `${letters(+part('day'))} ב${part('month').replace(/^ב(?=תשרי|חשוון|כסלו|טבת|שבט|אדר|ניסן|אייר|סיוון|תמוז|אב$|אלול)/, '')} ${letters(+part('year') % 1000)}`;
  return form === 'hebrew' ? text : `${say({ weekday: 'long' }, 'he')}, ${text}`;
}

// ---- Checkboxes ---------------------------------------------------------------------------

/** What a box is drawn as, on and off: Word's own, or `data-pagehtml-checkbox-signs`. */
const SIGNS = '\u2612\u2610';
/** The checkbox a text is: `span role="checkbox"`, whose text is its sign. */
export function checkboxOf(s: InlineStyle | undefined): { wrap: Wrap; on: boolean; signs: [string, string] } | null {
  const w = s?.wrap?.find(isBox);
  if (!w) return null;
  const [on, off] = [...(valueOf(w, 'data-pagehtml-checkbox-signs') ?? SIGNS), ...SIGNS];
  return { wrap: w, on: valueOf(w, 'aria-checked') === 'true', signs: [on, off] };
}
/** The boxes a run is: two that stand together are one run, and each sign is a box. */
export function boxesIn(text: string, r: Pick<Run, 'start' | 'end' | 'style'>): { start: number; end: number }[] {
  const box = checkboxOf(r.style), all = box ? [...text.slice(r.start, r.end)] : [], signs = box && [...box.signs, ...SIGNS];
  if (!signs || !all.length) return [];
  if (!all.every((c) => signs.includes(c))) return [{ start: r.start, end: r.end }];
  let at = r.start;
  return all.map((c) => ({ start: at, end: at += c.length }));
}
export const isBox = (w: Wrap) => w.tag === 'span' && w.attrs.some((a) => a.name === 'role' && a.value === 'checkbox');
export const checkboxWrap = (on: boolean, signs = SIGNS): Wrap => ({ tag: 'span', attrs: [{ name: 'role', value: 'checkbox' }, { name: 'aria-checked', value: String(on) }, ...(signs === SIGNS ? [] : [{ name: 'data-pagehtml-checkbox-signs', value: signs }])] });
/** The same look, and no box: what is written beside one. */
export const outOfBox = (doc: Doc, s: InlineStyle): InlineStyle => (s.wrap?.some(isBox) ? doc.style({ ...s, wrap: s.wrap.filter((w) => !isBox(w)) }) : s);

const valueOf = (w: Wrap | undefined, name: string) => w?.attrs.find((a) => a.name === name)?.value;
/** The date a text is, when it is one. `auto`: the form in which it becomes the day the file is opened on. */
export function dateOf(s: InlineStyle | undefined): { wrap: Wrap; day: string; auto?: DateForm } | null {
  const w = s?.wrap?.find((x) => x.tag === 'time');
  if (!w) return null;
  const auto = valueOf(w, 'data-pagehtml-today');
  return { wrap: w, day: valueOf(w, 'datetime') ?? '', ...(isDateForm(auto) ? { auto } : {}) };
}
export const dateWrap = (day: string, auto?: DateForm): Wrap => ({ tag: 'time', attrs: [{ name: 'datetime', value: day }, ...(auto ? [{ name: 'data-pagehtml-today', value: auto }] : [])] });
