// Citations and the list of sources. A citation holds its sources
// itself, as CSL-JSON (citationstyles.org), which reference managers write: it can be copied to
// another document, and undone, with nothing beside it. The styles are the common ones.
import { styleOf } from './format';
import { marksOf } from './marks';
import type { Block, Doc } from './model';
import type { ParagraphStyle } from './styles';

export interface CiteName { family?: string; given?: string; literal?: string }
export interface Source {
  id: string; type: string; title?: string; author?: CiteName[]; editor?: CiteName[]; issued?: { 'date-parts'?: (number | string)[][]; literal?: string };
  publisher?: string; 'publisher-place'?: string; 'container-title'?: string; volume?: string | number; issue?: string | number; page?: string; edition?: string | number; URL?: string; DOI?: string; [more: string]: unknown;
}
export interface CiteItem { id: string; /** The page. */ locator?: string; prefix?: string; suffix?: string; 'suppress-author'?: boolean; itemData: Source }
export const CITE_STYLES = ['apa', 'mla', 'chicago', 'ieee'] as const;
export type CiteStyle = (typeof CITE_STYLES)[number];
export const isCiteStyle = (v: unknown): v is CiteStyle => (CITE_STYLES as readonly unknown[]).includes(v);
export const SOURCE_TYPES = ['book', 'chapter', 'article-journal', 'article-newspaper', 'thesis', 'webpage'] as const;

/** What `data-pagehtml-cite` says; null: it is not one. */
export function readCite(v: string): CiteItem[] | null {
  try {
    const list = JSON.parse(v) as CiteItem[];
    return Array.isArray(list) && list.length > 0 && list.every((c) => c && typeof c.id === 'string' && c.itemData && typeof c.itemData === 'object' && (c.itemData.author === undefined || Array.isArray(c.itemData.author))) ? list : null;
  } catch { return null; }
}
export const citeValue = (items: CiteItem[]): string => JSON.stringify(items);

const str = (v: unknown) => (typeof v === 'string' || typeof v === 'number' ? String(v).trim() : '');
export const yearOf = (s: Source): string => str(s.issued?.['date-parts']?.[0]?.[0]) || (/\d{4}/.exec(str(s.issued?.literal))?.[0] ?? str(s.issued?.literal));
const hebrew = (s: Source) => /[\u05d0-\u05ea]/.test(`${str(s.title)}${s.author?.map((a) => a.family ?? a.literal).join('') ?? ''}`);
const last = (n: CiteName) => str(n.family) || str(n.literal) || str(n.given);
const initials = (n: CiteName, he: boolean) => str(n.given).split(/[\s.-]+/).filter(Boolean).map((g) => `${[...g][0]}${he ? '\u05f3' : '.'}`).join(' ');
const bare = (n: CiteName) => !str(n.family);

/** The words that differ by the source's own language. */
const words = (he: boolean) => (he ? { and: ' ו', etal: ' ואחרים', p: 'עמ\u05f3 ', nd: 'ללא תאריך', vol: 'כרך ', no: 'גיליון ', in: 'בתוך ', eds: 'עורך', ed: 'מהדורה ' } : { and: ' and ', etal: ' et al.', p: 'p. ', nd: 'n.d.', vol: 'vol. ', no: 'no. ', in: 'In ', eds: 'Ed.', ed: 'ed. ' });

/** Sources that are cited: each once, by the order they come in; the last thing said of one stands. */
export function sourcesOf(doc: Doc): Source[] {
  const all = new Map<string, Source>();
  for (const m of marksOf(doc, 'cite')) for (const c of readCite(m.mark.value) ?? []) all.set(c.id, { ...c.itemData, id: c.id });
  return [...all.values()];
}
/** The style of the document's citations: that of the first. */
export const citeStyleOf = (doc: Doc): CiteStyle => { const m = marksOf(doc, 'cite')[0]?.mark.more; return isCiteStyle(m) ? m : 'apa'; };

const nameKey = (s: Source) => (s.author?.length ? s.author : s.editor ?? []).map((a) => `${last(a)} ${str(a.given)}`).join(', ') || str(s.title);
const order = (a: Source, b: Source) => { const by = new Intl.Collator(hebrew(a) && hebrew(b) ? 'he' : 'en', { sensitivity: 'base', numeric: true }); return +hebrew(b) - +hebrew(a) || by.compare(nameKey(a), nameKey(b)) || by.compare(yearOf(a), yearOf(b)) || by.compare(str(a.title), str(b.title)); };
/** Two of one author and one year: 2019a, 2019b. */
function letters(sources: Source[]): Map<string, string> {
  const by = new Map<string, Source[]>(), out = new Map<string, string>();
  for (const s of [...sources].sort(order)) { const k = `${(s.author ?? []).map(last).join('|')}|${yearOf(s)}`; (by.get(k) ?? by.set(k, []).get(k)!).push(s); }
  for (const l of by.values()) if (l.length > 1 && yearOf(l[0])) l.forEach((s, i) => out.set(s.id, hebrew(s) ? `${'אבגדהוזחטיכלמנסעפצקרשת'[i] ?? i + 1}\u05f3` : String.fromCharCode(97 + (i % 26))));
  return out;
}
export interface Cited { sources: Source[]; style: CiteStyle; letters: Map<string, string>; /** By their order in the text. */ numbers: Map<string, number> }
export function citedIn(doc: Doc, style = citeStyleOf(doc)): Cited {
  const sources = sourcesOf(doc);
  return { sources, style, letters: letters(sources), numbers: new Map(sources.map((s, i) => [s.id, i + 1])) };
}

/** The names in a citation: the first alone when there are many. */
function short(s: Source, style: CiteStyle): string {
  const he = hebrew(s), w = words(he), a = s.author?.length ? s.author : s.editor ?? [];
  if (!a.length) return str(s.title) ? (he ? `״${str(s.title)}״` : `“${str(s.title)}”`) : s.id;
  if (a.length === 1) return last(a[0]);
  if (a.length === 2 || (a.length === 3 && style === 'chicago')) return `${a.slice(0, -1).map(last).join(', ')}${he ? w.and : style === 'apa' ? ' & ' : w.and}${last(a[a.length - 1])}`;
  return `${last(a[0])}${w.etal}`;
}
/** What a citation says in the text. */
export function citeText(items: CiteItem[], in_: Cited): string {
  const { style } = in_;
  const parts = items.map((c) => {
    const s = in_.sources.find((x) => x.id === c.id) ?? { ...c.itemData, id: c.id }, he = hebrew(s), w = words(he), page = str(c.locator);
    const own = (t: string) => `${c.prefix ? `${str(c.prefix)} ` : ''}${t}${c.suffix ? ` ${str(c.suffix)}` : ''}`;
    if (style === 'ieee') return own(`[${in_.numbers.get(c.id) ?? '?'}${page ? `, ${w.p}${page}` : ''}]`);
    const name = c['suppress-author'] ? '' : short(s, style), year = `${yearOf(s) || w.nd}${in_.letters.get(c.id) ?? ''}`;
    if (style === 'mla') return own([name, page].filter(Boolean).join(' '));
    return own(style === 'apa' ? [name, year, page && `${w.p}${page}`].filter(Boolean).join(', ') : `${[name, year].filter(Boolean).join(' ')}${page ? `, ${page}` : ''}`);
  });
  return style === 'ieee' ? parts.join(', ') : `(${parts.join('; ')})`;
}

export interface TextPart { text: string; italic?: true }
/** The names at the head of a source in the list. */
function names(s: Source, style: CiteStyle): string {
  const he = hebrew(s), w = words(he), a = s.author?.length ? s.author : s.editor ?? [];
  if (!a.length) return '';
  const back = (n: CiteName) => (bare(n) || !str(n.given) ? last(n) : `${last(n)}, ${str(n.given)}`), on = (n: CiteName) => (bare(n) ? last(n) : [str(n.given), last(n)].filter(Boolean).join(' '));
  const list = style === 'apa' ? a.map((n) => (bare(n) || !str(n.given) ? last(n) : `${last(n)}, ${initials(n, he)}`)) : style === 'ieee' ? a.map((n) => (bare(n) || !str(n.given) ? last(n) : `${initials(n, he)} ${last(n)}`)) : a.map((n, i) => (i ? on(n) : back(n)));
  const out = list.length === 1 ? list[0] : style === 'mla' && list.length > 2 ? `${list[0]}${he ? w.etal : ', et al.'}` : `${list.slice(0, -1).join(', ')}${he ? w.and : style === 'apa' ? ', & ' : style === 'ieee' && list.length === 2 ? ' and ' : ', and '}${list[list.length - 1]}`;
  return s.author?.length ? out : `${out} (${w.eds})`;
}
/** A source as the list says it. */
export function sourceText(s: Source, in_: Cited): TextPart[] {
  const { style } = in_, he = hebrew(s), w = words(he), out: TextPart[] = [], who = names(s, style), year = yearOf(s) ? `${yearOf(s)}${style === 'apa' || style === 'chicago' ? in_.letters.get(s.id) ?? '' : ''}` : w.nd;
  const title = str(s.title), inside = str(s['container-title']), place = str(s['publisher-place']), by = str(s.publisher), pages = str(s.page).replace(/-+/g, '–'), vol = str(s.volume), no = str(s.issue), url = str(s.DOI) ? `https://doi.org/${str(s.DOI).replace(/^https?:\/\/(dx\.)?doi\.org\//, '')}` : str(s.URL);
  const say = (text: string, italic?: true) => { if (text) out.push(italic ? { text, italic } : { text }); }, stop = (t: string) => (/[.?!׳]$/.test(t) ? t : `${t}.`), quote = (t: string, end = '') => (he ? `״${t}״${end}` : `“${t}${end}”`);
  const from = [place, by].filter(Boolean).join(': '), part = !!inside;
  if (style === 'ieee') {
    say(`[${in_.numbers.get(s.id)}] ${who ? `${who}, ` : ''}`);
    if (part) { say(`${quote(title, ',')} `); say(inside, true); } else say(title, true);
    say(`${[...(part ? ['', vol && `${w.vol}${vol}`, no && `${w.no}${no}`, pages && `${he ? w.p : 'pp. '}${pages}`, from, year] : ['']).filter((x, i) => !i || x)].join(', ')}${part ? '' : `. ${[from, year].filter(Boolean).join(', ')}`}.`);
  } else if (style === 'mla') {
    if (who) say(`${stop(who)} `);
    if (part) { say(`${quote(title, '.')} `); say(inside, true); say(`, ${[vol && `${w.vol}${vol}`, no && `${w.no}${no}`, by, year, pages && `${he ? w.p : 'pp. '}${pages}`].filter(Boolean).join(', ')}.`); } else { say(title, true); say(`. ${[by || place, year].filter(Boolean).join(', ')}.`); }
  } else {
    if (who) say(style === 'apa' ? `${who} (${year}). ` : `${stop(who)} ${year}. `);
    const after = who ? '' : style === 'apa' ? ` (${year}).` : ` ${year}.`;
    if (part && s.type === 'chapter') {
      say(style === 'apa' ? `${stop(title)}${after} ${w.in}` : `${quote(title, '.')}${after} ${w.in}`);
      say(inside, true);
      say(`${pages ? (style === 'apa' ? ` (${he ? w.p : 'pp. '}${pages})` : `, ${pages}`) : ''}. ${from ? stop(style === 'apa' ? by || place : from) : ''}`.trimEnd());
    } else if (part) {
      say(style === 'apa' ? `${stop(title)}${after} ` : `${quote(title, '.')}${after} `);
      say(inside, true);
      if (style === 'apa') { if (vol) { say(', '); say(vol, true); } say(`${no ? `(${no})` : ''}${pages ? `, ${pages}` : ''}.`); } else say(`${vol ? ` ${vol}` : ''}${no ? ` (${no})` : ''}${pages ? `: ${pages}` : ''}.`);
    } else { say(title, true); say(`.${after}${from ? ` ${stop(style === 'apa' ? by || place : from)}` : ''}`); }
  }
  if (url) say(` ${url}${style === 'mla' ? '.' : ''}`);
  return out.reduce<TextPart[]>((l, p) => { const z = l[l.length - 1]; if (z && z.italic === p.italic) z.text += p.text; else l.push({ ...p }); return l; }, []);
}
/** The sources in the order the list has them. */
export const listed = (in_: Cited): Source[] => (in_.style === 'ieee' ? in_.sources : [...in_.sources].sort(order));

const NAME = /^(bibliography|ביבליוגרפיה)$/i;
export const isBibliography = (b: Block, styles: ParagraphStyle[]): boolean => b.note === undefined && b.endnote === undefined && NAME.test(styleOf(b, styles)?.name ?? '');
/** The list of sources of a document, from index `from` until `to`. */
export function bibliographyAt(doc: Doc, styles: ParagraphStyle[]): { from: number; to: number } | null {
  const from = doc.blocks.findIndex((b) => isBibliography(b, styles));
  if (from < 0) return null;
  let to = from + 1;
  while (doc.blocks[to] && isBibliography(doc.blocks[to], styles)) to++;
  return { from, to };
}
/** An id for a new source: its author and year. */
export function newSourceId(s: Source, used: ReadonlySet<string>): string {
  const base = `${last(s.author?.[0] ?? {}) || str(s.title).split(/\s+/).slice(0, 2).join('') || 'source'}${yearOf(s)}`.replace(/[\s"'<>&]+/g, '');
  let id = base;
  for (let n = 2; used.has(id); n++) id = `${base}-${n}`;
  return id;
}
/** `Family, Given; Family, Given`, as one writes it. */
export const readNames = (t: string): CiteName[] => t.split(/\s*;\s*/).filter(Boolean).map((n) => { const [family, given] = n.split(/\s*,\s*/); return given ? { family, given } : { literal: n.trim() }; });
export const writeNames = (a: CiteName[] | undefined): string => (a ?? []).map((n) => (str(n.family) && str(n.given) ? `${str(n.family)}, ${str(n.given)}` : last(n))).join('; ');
