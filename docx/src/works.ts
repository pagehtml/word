// Fields of Word that the format has as marks on text: places of an index and
// the index itself, citations with their sources, the name of the file, sums, and fields of a merge.
import { citeValue, isCiteStyle, readCite, SOURCE_TYPES, type CiteItem, type CiteStyle, type Source } from '../../document/src/cite';
import { indexPath, indexValue } from '../../document/src/indexes';
import { markAttrs, type TextMark } from '../../document/src/marks';
import type { Forms } from './forms';
import { decode } from './inspect';
import { esc } from './look';

/** What a field is, by the words that make it: null, none of these. `none`: it is one, and has nothing the format can say. */
const text = (v: string | undefined) => (v ?? '').replace(/^[\u201c\u201d"]|[\u201c\u201d"]$/g, '').replace(/\\(["\\])/g, '$1').trim();
/** A field's words: in quotes, or up to a space. */
const words = (instr: string) => (instr.match(/\\[a-z*#@!](?=\s|$|")|["\u201c\u201d](?:\\.|[^"\u201c\u201d\\])*["\u201c\u201d]|\S+/gi) ?? []);
function switches(list: string[]): Map<string, string> {
  const out = new Map<string, string>();
  for (let i = 0; i < list.length; i++) if (/^\\[a-z*#@!]$/i.test(list[i])) out.set(list[i].slice(1).toLowerCase(), list[i + 1] && !/^\\[a-z*#@!]$/i.test(list[i + 1]) ? text(list[++i]) : '');
  return out;
}

const PARA = /^<\/?w:p[ >]/;
const T = /<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g;
const plain = (run: string) => decode([...run.matchAll(T)].map((m) => m[1]).join(''));

export class Works {
  /** Places of the index, by the entry, with the bookmark of each. */
  readonly places = new Map<string, string[]>();
  readonly count = { index: 0, cite: 0, file: 0, formula: 0, merge: 0 };
  /** Entries with no word beside them, ranges of pages, lines of the index whose pages stay as they are, citations of a source that is not in the file. */
  readonly lost = { place: 0, range: 0, line: 0, source: 0 };
  /** The style citations are written in, as the file or their look says. */
  private style: CiteStyle | undefined;
  private next = 0;
  constructor(private forms: Forms, private sources: Map<string, Source>, style: CiteStyle | undefined) { this.style = style; }

  mark(xml: string): string {
    if (!/<w:instrText/.test(xml)) return xml;
    interface Piece { x: string; run: boolean }
    interface Field { instr: string; at: Piece; said: Piece[]; past: boolean; all: Piece[] }
    const out: Piece[] = [], open: Field[] = [];
    let last: Piece | undefined, wait: TextMark[] = [];
    const push = (x: string, run = false) => { const p = { x, run }; out.push(p); for (const f of open) f.all.push(p); return p; };
    /** The last word of a run, or its first, apart from the rest. */
    const word = (p: Piece, end: boolean): Piece => {
      const m = /^([\s\S]*)<w:t(?: [^>]*)?>([^<]*)<\/w:t>(\s*<\/w:r>)$/.exec(p.x);
      if (!m || [...p.x.matchAll(T)].length !== 1) return p;
      const w = (end ? /^([\s\S]*?)(\S+)(\s*)$/ : /^(\s*)(\S+)([\s\S]*)$/).exec(m[2]);
      if (!w || (!w[1] && !w[3])) return p;
      const again = /^<w:r(?: [^>]*)?>\s*(?:<w:rPr>[\s\S]*?<\/w:rPr>)?/.exec(m[1])![0], t = (s: string) => `<w:t xml:space="preserve">${s}</w:t></w:r>`;
      const one: Piece = { x: `${w[1] ? again : m[1]}${t(w[2])}`, run: true }, at = out.indexOf(p);
      out.splice(at, 1, ...(w[1] ? [{ x: `${m[1]}${t(w[1])}`, run: true }] : []), one, ...(w[3] ? [{ x: `${again}${t(w[3])}`, run: true }] : []));
      return one;
    };
    const place = (p: Piece, m: TextMark) => {
      // A place this program marked before has its bookmark right there.
      const own = /<w:bookmarkStart [^>]*w:name="(index-\d+)"\/>\s*<w:bookmarkEnd [^>]*\/>\s*$/.exec(out[out.indexOf(p) - 1]?.x ?? '')?.[1];
      this.count.index++;
      let id = own ?? '';
      while (!id) { const one = `index-${this.next++}`; if (!xml.includes(`w:name="${one}"`)) id = one; }
      const key = JSON.stringify(indexPath(m.value));
      if (!m.more) (this.places.get(key) ?? this.places.set(key, []).get(key)!).push(id);
      p.x = `${m.more || own ? '' : `<w:bookmarkStart w:id="${90000 + this.count.index}" w:name="${id}"/><w:bookmarkEnd w:id="${90000 + this.count.index}"/>`}${this.forms.mark1(p.x, markAttrs(m))}`;
    };
    let from = 0;
    for (const m of xml.matchAll(/<\/?w:p(?: [^>]*)?>|<w:r(?: [^>]*)?>(?:(?!<\/w:r>)[\s\S])*<\/w:r>/g)) {
      if (m.index > from) push(xml.slice(from, m.index));
      from = m.index + m[0].length;
      if (PARA.test(m[0])) { this.lost.place += wait.length; wait = []; last = undefined; push(m[0]); continue; }
      const p = push(m[0], true);
      for (const t of m[0].matchAll(/<w:fldChar [^>]*w:fldCharType="(\w+)"|<w:instrText(?: [^>]*)?>([^<]*)/g)) {
        if (t[1] === 'begin') { open.push({ instr: '', at: p, said: [], past: false, all: [p] }); continue; }
        const f = open[open.length - 1];
        if (!f) continue;
        if (t[2] !== undefined) { if (!f.past) f.instr += decode(t[2]); continue; }
        if (t[1] === 'separate') { f.past = true; continue; }
        if (t[1] !== 'end') continue;
        open.pop();
        const made = this.read(f.instr, plain(f.said.map((x) => x.x).join('')));
        if (!made) continue;
        if (made.kind !== 'index') { if (f.said.length) { this.count[made.kind]++; for (const x of f.said) x.x = this.forms.mark1(x.x, markAttrs(made)); } continue; }
        // Its own runs say nothing, and are out; the word before it is its place.
        for (const x of f.all) if (x.run) x.x = '';
        if (last && !f.all.includes(last)) { last = word(last, true); place(last, made); } else wait.push(made);
      }
      const inField = open.some((f) => !f.past);
      if (!inField && /<w:t[ >]/.test(p.x) && plain(p.x).trim()) {
        for (const f of open) f.said.push(p);
        last = p;
        if (wait.length) { last = word(p, false); for (const w of wait) place(last, w); wait = []; }
      } else if (!inField && /<w:t[ >]/.test(p.x)) for (const f of open) f.said.push(p);
    }
    push(xml.slice(from));
    return out.map((p) => p.x).join('');
  }

  private read(instr: string, shown: string): TextMark | null {
    const list = words(instr.trim()), name = (list[0] ?? '').toUpperCase(), s = switches(list.slice(1)), arg = list[1] && !/^\\[a-z*#@!]$/i.test(list[1]) ? text(list[1]) : '';
    if (name === 'XE') {
      const path = indexPath(arg.replace(/;[^:]*(?=:|$)/g, ''));
      if (!path.length) return null;
      if (s.has('r')) this.lost.range++;
      return { kind: 'index', value: indexValue(path), ...(s.get('t') ? { more: s.get('t')! } : {}) };
    }
    if (name === 'FILENAME') return shown.trim() ? { kind: 'file', value: /\.\w{3,5}\s*$/.test(shown) || s.has('p') ? 'full' : 'name' } : null;
    if (name === 'MERGEFIELD') return arg ? { kind: 'merge', value: arg } : null;
    if (/^\s*=/.test(instr)) {
      // `= 1 \* GB3` is a number in a ring, not a sum.
      if (/\\\*\s*(?!MERGEFORMAT|CHARFORMAT)/i.test(instr)) return null;
      const f = instr.replace(/^\s*=/, '').replace(/\\[*#@][\s\S]*$/, '').trim(), as = s.get('#');
      return f ? { kind: 'formula', value: f, ...(as ? { more: as } : {}) } : null;
    }
    if (name === 'CITATION') return this.cite(this.items(list), shown);
    if (name === 'ADDIN' && /CSL_CITATION/.test(instr)) {
      try {
        const said = JSON.parse(instr.slice(instr.indexOf('{'))) as { citationItems?: (Partial<CiteItem> & { id?: unknown; uris?: unknown })[] };
        const items = (said.citationItems ?? []).flatMap((c): CiteItem[] => (c.itemData ? [{ id: String(c.itemData.id ?? c.id), ...Object.fromEntries((['locator', 'prefix', 'suffix', 'suppress-author'] as const).flatMap((k) => (c[k] ? [[k, c[k]]] : []))), itemData: slim({ ...c.itemData, id: String(c.itemData.id ?? c.id) }) }] : []));
        return this.cite(items, shown);
      } catch { return null; }
    }
    return null;
  }
  private cite(items: CiteItem[], shown: string): TextMark | null {
    if (!items.length || !readCite(citeValue(items))) { this.lost.source++; return null; }
    this.style ??= /^\s*\[\d/.test(shown) ? 'ieee' : /\d{4}/.test(shown) ? (/,\s*\d{4}/.test(shown) ? 'apa' : 'chicago') : 'mla';
    return { kind: 'cite', value: citeValue(items), more: this.style };
  }
  private items(list: string[]): CiteItem[] {
    const out: CiteItem[] = [];
    const add = (tag: string) => { const s = this.sources.get(tag.toLowerCase()); if (s) out.push({ id: s.id, itemData: s }); return !!s; };
    let all = add(text(list[1]));
    for (let i = 2; i < list.length; i++) {
      const it = out[out.length - 1], v = () => text(list[++i]);
      if (list[i] === '\\m') all = add(v()) && all; else if (!it) continue; else if (list[i] === '\\p') it.locator = v(); else if (list[i] === '\\f') it.prefix = v(); else if (list[i] === '\\s') it.suffix = v(); else if (list[i] === '\\n') it['suppress-author'] = true; else if (list[i] === '\\l') i++;
    }
    return all ? out : [];
  }

  /**
   * The pages in the lines of an index follow the text: each number is a reference to its place. When Word shows
   * fewer numbers than there are places, some being on one page, which is which is not known, and they stay.
   * `level`: of a paragraph's style, 1 to 9; `ref`: the text of a number, as a reference to a bookmark.
   */
  lines(xml: string, level: (ppr: string) => number | undefined, ref: (id: string, shown: string) => string): string {
    if (!this.places.size) return xml;
    const at: string[] = [];
    return xml.replace(/<w:p(?: [^>]*)?>(?:(?!<w:p[ >])[\s\S])*?<\/w:p>/g, (p) => {
      const n = level(/<w:pPr>[\s\S]*?<\/w:pPr>/.exec(p)?.[0] ?? '');
      if (!n) return p;
      const said = [...p.replace(/<w:tab\/>/g, '<w:t>\t</w:t>').matchAll(T)].map((m) => decode(m[1])).join(''), m = /^([\s\S]*?)[,\s]\s*(\d+(?:\s*,\s*\d+)*)\s*$/.exec(said);
      at.length = n - 1;
      at[n - 1] = (m?.[1] ?? said).replace(/,\s*$/, '').replace(/\s+/g, ' ').trim();
      const ids = m && this.places.get(JSON.stringify([...at].map((x) => x ?? '')));
      if (!m) { if (/\d\s*$/.test(said)) this.lost.line++; return p; }
      // References of Word's own are live as they are.
      if (/PAGEREF/.test(p)) return p;
      const pages = m[2].split(',').length;
      if (!ids || (ids.length !== pages && pages !== 1)) { this.lost.line++; return p; }
      let left = said.length - m[2].length - (/\s*$/.exec(said)![0].length), k = 0;
      return p.replace(/<w:tab\/>|<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g, (t, w: string | undefined) => {
        if (w === undefined) { left--; return t; }
        const s = decode(w), from = Math.max(0, left);
        left -= s.length;
        if (from >= s.length) return t;
        return `<w:t xml:space="preserve">${esc(s.slice(0, from))}${s.slice(from).replace(/\d+/g, (d) => (ids[k] ? ref(ids[k++], d) : d))}</w:t>`;
      });
    });
  }
}

/** What of a source is kept: what a list of sources shows. A manager's own notes, files and abstracts stay with it. */
const KEPT = ['id', 'type', 'title', 'author', 'editor', 'issued', 'publisher', 'publisher-place', 'container-title', 'volume', 'issue', 'page', 'edition', 'URL', 'DOI'];
const slim = (s: Source): Source => Object.fromEntries(KEPT.flatMap((k) => (s[k] !== undefined ? [[k, s[k]]] : []))) as Source;

const TYPES: [RegExp, string][] = [[/^BookSection$/, 'chapter'], [/^JournalArticle$/, 'article-journal'], [/^ArticleInAPeriodical$/, 'article-newspaper'], [/^(InternetSite|DocumentFromInternetSite|ElectronicSource)$/, 'webpage'], [/^ConferenceProceedings$/, 'chapter'], [/^Report$/, 'book']];
/** The sources of a Word file (`customXml`), as CSL-JSON, and the style it writes them in. */
export function wordSources(parts: string[]): { sources: Map<string, Source>; style?: CiteStyle } {
  const sources = new Map<string, Source>(), xml = parts.find((x) => /<(?:\w+:)?Sources [^>]*officeDocument\/2006\/bibliography/.test(x)) ?? '';
  const tag = (x: string, n: string) => decode(new RegExp(`<(?:\\w+:)?${n}>([^<]*)<`).exec(x)?.[1] ?? '').trim();
  for (const m of xml.matchAll(/<(?:\w+:)?Source>([\s\S]*?)<\/(?:\w+:)?Source>/g)) {
    const x = m[1], id = tag(x, 'Tag');
    if (!id) continue;
    const people = (role: string) => {
      const p = new RegExp(`<(?:\\w+:)?${role}>\\s*(<(?:\\w+:)?(?:NameList|Corporate)>[\\s\\S]*?)</(?:\\w+:)?${role}>`).exec(x)?.[1] ?? '', whole = tag(p, 'Corporate');
      return whole ? [{ literal: whole }] : [...p.matchAll(/<(?:\w+:)?Person>([\s\S]*?)<\/(?:\w+:)?Person>/g)].map((q) => ({ family: tag(q[1], 'Last'), given: [tag(q[1], 'First'), tag(q[1], 'Middle')].filter(Boolean).join(' ') })).map((n) => (n.given ? n : { literal: n.family }));
    };
    const kind = tag(x, 'SourceType'), year = tag(x, 'Year'), author = people('Author'), editor = people('Editor');
    const s: Source = { id, type: TYPES.find(([re]) => re.test(kind))?.[1] ?? 'book' };
    const say = (k: string, v: string) => { if (v) s[k] = v; };
    say('title', tag(x, 'Title')); if (author.length) s.author = author; if (editor.length) s.editor = editor;
    if (year) s.issued = /^\d+$/.test(year) ? { 'date-parts': [[+year]] } : { literal: year };
    say('publisher', tag(x, 'Publisher') || tag(x, 'Institution')); say('publisher-place', tag(x, 'City'));
    say('container-title', tag(x, 'JournalName') || tag(x, 'BookTitle') || tag(x, 'PeriodicalTitle') || tag(x, 'ConferenceName') || tag(x, 'InternetSiteTitle'));
    say('volume', tag(x, 'Volume')); say('issue', tag(x, 'Issue')); say('page', tag(x, 'Pages')); say('edition', tag(x, 'Edition')); say('URL', tag(x, 'URL')); say('DOI', tag(x, 'DOI'));
    sources.set(id.toLowerCase(), s);
  }
  const named = /(?:SelectedStyle|StyleName)="([^"]*)"/g, style = [...xml.matchAll(named)].map((m) => /APA|MLA|CHICAGO|IEEE/i.exec(m[1])?.[0].toLowerCase()).find(isCiteStyle);
  return { sources, ...(style && sources.size ? { style } : {}) };
}

// To Word.

/** The words of the field a mark is in Word. `tag`: what a source is called there. */
export function fieldOf(m: TextMark, tag: (id: string) => string): string | null {
  const q = (s: string) => `"${s.replace(/["\\]/g, '\\$&')}"`;
  if (m.kind === 'file') return 'FILENAME';
  if (m.kind === 'merge') return `MERGEFIELD ${/^[\p{L}\p{N}_]+$/u.test(m.value) ? m.value : q(m.value)}`;
  if (m.kind === 'formula') return `=${m.value}${m.more ? ` \\# "${m.more.replace(/"/g, '')}"` : ''}`;
  if (m.kind === 'index') return `XE ${q(m.value).replace(/\\\\:/g, '\\:')}${m.more ? ` \\t ${q(m.more)}` : ''}`;
  const items = readCite(m.value);
  if (!items) return null;
  return items.map((c, i) => `${i ? '\\m ' : 'CITATION '}${tag(c.id)}${i ? '' : ' \\l 1033'}${c.locator ? ` \\p ${q(String(c.locator))}` : ''}${c.prefix ? ` \\f ${q(c.prefix)}` : ''}${c.suffix ? ` \\s ${q(c.suffix)}` : ''}${c['suppress-author'] ? ' \\n' : ''}`).join(' ');
}
const FILES: Record<CiteStyle, [string, string]> = { apa: ['\\APASixthEditionOfficeOnline.xsl', 'APA'], mla: ['\\MLASeventhEditionOfficeOnline.xsl', 'MLA'], chicago: ['\\CHICAGO.XSL', 'Chicago'], ieee: ['\\IEEE2006OfficeOnline.xsl', 'IEEE'] };
const KINDS: Record<string, string> = { chapter: 'BookSection', 'article-journal': 'JournalArticle', 'article-newspaper': 'ArticleInAPeriodical', webpage: 'InternetSite', thesis: 'Report', book: 'Book' } satisfies Record<(typeof SOURCE_TYPES)[number], string>;
/** The part that says the sources. */
export function sourcesXml(sources: Source[], style: CiteStyle, tag: (id: string) => string): string {
  const t = (n: string, v: unknown) => (v === undefined || v === '' ? '' : `<b:${n}>${esc(String(v))}</b:${n}>`);
  const people = (role: string, a: Source['author']) => (!a?.length ? '' : `<b:${role}>${a.length === 1 && a[0].literal ? t('Corporate', a[0].literal) : `<b:NameList>${a.map((p) => `<b:Person>${t('Last', p.family ?? p.literal)}${t('First', p.given)}</b:Person>`).join('')}</b:NameList>`}</b:${role}>`);
  const one = (s: Source) => {
    const kind = KINDS[s.type] ?? 'Book', inside = { BookSection: 'BookTitle', JournalArticle: 'JournalName', ArticleInAPeriodical: 'PeriodicalTitle', InternetSite: 'InternetSiteTitle' }[kind];
    return `<b:Source>${t('Tag', tag(s.id))}${t('SourceType', kind)}<b:Author>${people('Author', s.author)}${people('Editor', s.editor)}</b:Author>${t('Title', s.title)}${t('Year', s.issued?.['date-parts']?.[0]?.[0] ?? s.issued?.literal)}${t('City', s['publisher-place'])}${t(kind === 'Report' ? 'Institution' : 'Publisher', s.publisher)}${inside ? t(inside, s['container-title']) : ''}${t('Volume', s.volume)}${t('Issue', s.issue)}${t('Pages', s.page)}${t('Edition', s.edition)}${t('URL', s.URL)}${t('DOI', s.DOI)}</b:Source>`;
  };
  return `<b:Sources xmlns:b="http://schemas.openxmlformats.org/officeDocument/2006/bibliography" xmlns="http://schemas.openxmlformats.org/officeDocument/2006/bibliography" SelectedStyle="${FILES[style][0]}" StyleName="${FILES[style][1]}">${sources.map(one).join('')}</b:Sources>`;
}
