// Word's pages: sections, running heads and page numbers, columns, and
// breaks inside a paragraph, in the format's terms.
//
// The document's page is that of the section most of the text is in. Every other look of a page
// is a named page, with a size of its own where Word's is another. On paper of the document's
// size, a section whose text is narrower or wider stands in an element with side margins of its
// own, so its lines are as wide as Word's: a section may start in the middle of a page.
import { withoutBoxes } from './onpage';
import { contentCss } from '../../document/src/pages';
import { singleLine } from '../../document/src/like';
import { say } from '../../document/src/words';
import { headAsRead, PLACED, placedIn } from './heads';
import type { Notice } from './inspect';
import { topLevel } from './notes';
import { textWidth } from './chart';
import { ALIGN, apart, PARA, RUN } from './xml';
import { lineHeight, lookOf, pt, quoted, scriptOfRun, spaceAfter, spaceBefore, wholeRunCss, write, type Decls, type Sheet, type Theme } from './text';
import { decode } from './inspect';
import { cssColor } from './theme';
import { borderArtOf, cssBorder, listStyle, merge, readParaProps, readRunProps, sameArt, type ParaProps, type Styles } from './word';

// ---- Breaks inside a paragraph ------------------------------------------------------------

const BREAK = /<w:br [^>]*w:type="(page|column)"[^>]*\/>/;
/** What a paragraph holds that Word shows, or that something points at. */
const SHOWN = /<w:t[ >]|<w:tab\/>|<w:drawing|<w:pict|<w:object|<mc:Alt|<w:br\/>|<w:sym |<m:oMath|<w:boxed|<w:(?:foot|end)noteReference\b/;

/**
 * Word breaks a page or a column in the middle of a paragraph; the format breaks before a block.
 * A paragraph with text on both sides of a break becomes two, the second going on with no
 * indent and no space above. A break that ends a paragraph is marked on it (`w:breakAfter`),
 * for the one after. The mark is made in the XML, so everything after reads it as Word's own.
 */
export function splitBreaks(doc: string): string {
  let depth = 0, at = 0;
  const [body, ...boxes] = doc.split('<!--box-->');
  const out = body.replace(PARA, (all, attrs: string = '', inner: string, offset: number) => {
    // Word passes over a break in a cell.
    for (const t of body.slice(at, offset).matchAll(/<(\/?)w:tbl>/g)) depth += t[1] ? -1 : 1;
    at = offset;
    if (depth || !BREAK.test(inner)) return all;
    const ppr = inner.match(/^\s*<w:pPr>[\s\S]*?<\/w:pPr>/)?.[0] ?? '';
    const sect = ppr.match(/<w:sectPr[ >][\s\S]*?<\/w:sectPr>/)?.[0] ?? '';
    const props = ppr.replace(sect, '').replace(/^\s*<w:pPr>|<\/w:pPr>$/g, '');
    // The pieces between the breaks. A break inside an element around runs (a link, an insertion) cuts nothing: it counts where the text after it ends.
    const pieces: { xml: string; kind?: string }[] = [{ xml: '' }];
    let nested = 0;
    const listed = /<w:numPr>/.test(props);
    for (const t of inner.slice(ppr.length).matchAll(/<w:r(?: [^>]*)?>[\s\S]*?<\/w:r>|<(\/?)(?:w:(?:hyperlink|ins|del|moveFrom|moveTo|sdt|sdtContent|smartTag|customXml))(?: [^>]*?)?(\/?)>|<[^>]*>|[^<]+/g)) {
      const last = pieces[pieces.length - 1];
      if (t[1] !== undefined && !t[0].startsWith('<w:r') && !t[2]) nested += t[1] ? -1 : 1;
      const br = t[0].startsWith('<w:r') ? t[0].match(BREAK) : null;
      if (!br) { last.xml += t[0]; continue; }
      const open = t[0].match(/^<w:r(?: [^>]*)?>\s*(?:<w:rPr>[\s\S]*?<\/w:rPr>)?/)![0];
      const parts = t[0].slice(open.length, -'</w:r>'.length).split(new RegExp(BREAK.source));
      // parts: text, kind, text, kind, text...
      last.xml += parts[0] ? `${open}${parts[0]}</w:r>` : '';
      for (let i = 1; i < parts.length; i += 2) {
        const rest = parts[i + 1] ? `${open}${parts[i + 1]}</w:r>` : '';
        if (nested || (listed && SHOWN.test(pieces[pieces.length - 1].xml))) { pieces[pieces.length - 1].kind ??= `after ${parts[i]}`; pieces[pieces.length - 1].xml += rest; }
        else pieces.push({ xml: rest, kind: parts[i] });
      }
    }
    // A break with nothing shown before it is before the text; with nothing after, it is after.
    let made = '';
    let kind = '', text = '', after = '', started = false;
    const flush = (last: boolean) => {
      const mark = (kind === 'page' ? '<w:pageBreakBefore/>' : kind === 'column' ? '<w:columnBreakBefore/>' : '') + (after ? `<w:breakAfter w:kind="${after}"/>` : '') + (started ? '<w:goesOn/>' : '');
      const own = started ? props.replace(/<w:pageBreakBefore[^>]*\/>/, '').replace(/<w:numPr>[\s\S]*?<\/w:numPr>/, '') : props;
      made += `<w:p${attrs}><w:pPr>${mark}${own}${last ? sect : ''}</w:pPr>${text}</w:p>`;
      started = true;
    };
    pieces.forEach((p) => {
      const [, trailing] = p.kind?.match(/^after (\w+)$/) ?? [];
      if (p.kind && !trailing) {
        if (SHOWN.test(text)) { if (SHOWN.test(p.xml) || pieces.indexOf(p) < pieces.length - 1) { flush(false); text = ''; kind = p.kind; } else after = p.kind; }
        else kind = kind === 'page' ? kind : p.kind;
      }
      text += p.xml;
      if (trailing) after = trailing;
    });
    // Nothing but a break: Word's line for it is the last of its page, where it shows nothing.
    if (!SHOWN.test(text) && kind) { after = kind; kind = ''; }
    flush(true);
    return made;
  });
  return [out, ...boxes].join('<!--box-->');
}

/** What splitBreaks wrote in a paragraph's properties. */
export const breaksOf = (ppr: string) => ({
  column: /<w:columnBreakBefore\/>/.test(ppr),
  after: ppr.match(/<w:breakAfter w:kind="(page|column)"\/>/)?.[1] as 'page' | 'column' | undefined,
  goesOn: /<w:goesOn\/>/.test(ppr),
});

// ---- Sections -----------------------------------------------------------------------------

type HeadKind = 'default' | 'even' | 'first';
export interface Section {
  /** How it starts: Word's own, a page for what Word starts on one. */
  start: 'continuous' | 'page' | 'recto' | 'verso';
  w: number;
  h: number;
  /** Twentieths of a point, the gutter reckoned in; left and right as on an odd page. */
  top: number;
  right: number;
  bottom: number;
  left: number;
  header: number;
  footer: number;
  cols: number;
  gap: number;
  rtl: boolean;
  title: boolean;
  fmt?: string;
  first?: number;
  heads: { header: Partial<Record<HeadKind, string>>; footer: Partial<Record<HeadKind, string>> };
  /** Columns of different widths: each one's and the space after it, in turns. */
  widths?: number[];
  /** The columns of the notes (`w15:footnoteColumns`), when there is more than one. */
  noteCols?: number;
  /** A line between the columns. */
  ruled: boolean;
  /** The line around its pages. */
  frame?: PageFrame;
  /** Where its text stands in the height of the page, and how its lines are numbered: as the format writes them. */
  align?: string; numbers?: string;
  /** The headings whose number stands before the number of the page, and what is between them. */
  chapter?: { level: number; after: string };
  /** The distance between the lines of its grid. */
  grid?: number;
  /** Its text is written on its side. `true`: in Word alone, for most of it is Chinese or Japanese, whose letters stand upright there. */
  turn?: 90 | 270 | true;
}

/** Word's `chapSep`. */
const CHAPTER: Record<string, string> = { hyphen: '-', period: '.', colon: ':', emDash: '\u2014', enDash: '\u2013' };
const SECT = /<w:sectPr(?: [^>]*)?(?:\/>|>[\s\S]*?<\/w:sectPr>)/g;
export const sectionEnds = (ppr: string) => /<w:sectPr[ >/]/.test(ppr);

/** The mark of this paragraph is deleted in a tracked change. */
const MARK_DELETED = /<w:rPr>(?:<w:ins [^>]*\/>)?<w:del [^>]*\/>/;
/** A section whose last mark is deleted goes on into the next one, which says how both are set. */
export const sectionsJoined = (xml: string) => xml.replace(/<w:pPr>(?:(?!<\/w:pPr>)[\s\S])*<w:sectPr[ >/](?:(?!<\/w:pPr>)[\s\S])*<\/w:pPr>/g, (ppr) =>
  (MARK_DELETED.test(ppr) ? ppr.replace(/<w:sectPrChange [\s\S]*?<\/w:sectPrChange>/g, '').replace(SECT, '') : ppr));

type Sides<T> = Partial<Record<'top' | 'right' | 'bottom' | 'left', T>>;
/** Word's line around a page: each side with its distance (points), from the paper's edge or from the text; and the pages it is on. */
interface PageFrame { from: 'page' | 'text'; on: 'all' | 'first' | 'rest'; sides: Sides<{ space: number; width: number; css: string; color: string }>; exact: boolean }
function frameOf(sect: string): { frame?: PageFrame } {
  const x = sect.match(/<w:pgBorders\b[^>]*>[\s\S]*?<\/w:pgBorders>/)?.[0];
  if (!x) return {};
  const head = x.slice(0, x.indexOf('>') + 1), sides: PageFrame['sides'] = {};
  let exact = true;
  for (const side of ['top', 'right', 'bottom', 'left'] as const) {
    const t = x.match(new RegExp(`<w:${side} [^>]*>`))?.[0], at = (n: string) => t?.match(new RegExp(` w:${n}="([^"]*)"`))?.[1], val = at('val');
    if (!val || /^(nil|none)$/.test(val)) continue;
    const c = at('color'), sz = +(at('sz') ?? 4), b = cssBorder(val, sz), art = borderArtOf(val);
    if (!b.as && !sameArt(val)) exact = false;
    // A row of pictures is as wide as it says in points, not in eighths. Two lines: the thick as it says, and three quarters of a point twice.
    sides[side] = { space: +(at('space') ?? 0), width: !art ? b.width : /-/.test(art) ? sz / 8 + 1.5 : Math.max(1, sz), css: art ?? b.css, color: cssColor(c) ?? '#000' };
  }
  if (!Object.keys(sides).length) return {};
  const on = head.match(/ w:display="(\w+)"/)?.[1];
  return { frame: { from: / w:offsetFrom="page"/.test(head) ? 'page' : 'text', on: on === 'firstPage' ? 'first' : on === 'notFirstPage' ? 'rest' : 'all', sides, exact } };
}

/** A section's column, in points; the first one's place on the page. */
export function columnOf(s: Section | undefined): { width: number; left: number; right: number; page: number; high?: number; top?: number; bottom?: number; rtl?: true } {
  if (!s) return { width: 451, left: 72, right: 72, page: 595 };
  // Of a page on its side: as it is laid out, straight.
  if (typeof s.turn === 'number') { const [l, r, t, b] = s.turn === 90 ? [s.top, s.bottom, s.right, s.left] : [s.bottom, s.top, s.left, s.right], { turn: _, ...as } = s; return columnOf({ ...as, w: s.h, h: s.w, left: Math.abs(l), right: Math.abs(r), top: t, bottom: b }); }
  const own = s.w - s.left - s.right, width = s.cols > 1 ? (own - s.gap * (s.cols - 1)) / s.cols : own;
  return { width: width / 20, left: s.left / 20, right: s.right / 20, page: s.w / 20, high: s.h / 20, top: Math.abs(s.top) / 20, bottom: Math.abs(s.bottom) / 20, ...(s.rtl ? { rtl: true as const } : {}) };
}

/** Word's `textDirection` of a section. The others stay as they are written. */
const TURN: Record<string, 90 | 270 | true> = { tbRl: 90, tbRlV: 90, rl: 90, rlV: 90, btLr: 270, tbLrV: true, lrTbV: true, lrV: true };
const PAGE_ALIGN: Record<string, string> = { center: 'center', bottom: 'end', both: 'space-between' }, RESTART: Record<string, string> = { newPage: 'page', newSection: 'section', continuous: 'document' };

export function readSections(doc: string, settings: string): { sections: Section[]; mirrored: boolean } {
  const on = (xml: string, tag: string) => new RegExp(`<w:${tag}(?: w:val="(?:1|true|on)")?\\s*/>`).test(xml);
  const mirrored = on(settings, 'mirrorMargins');
  const sections: Section[] = [];
  let from = 0;
  for (const m of doc.matchAll(SECT)) {
    const x = m[0], prev = sections[sections.length - 1];
    const tag = (t: string) => x.match(new RegExp(`<w:${t}[ />][^>]*>?`))?.[0] ?? '';
    const n = (t: string, name: string) => { const v = tag(t).match(new RegExp(` w:${name}="(-?[\\d.]+)"`))?.[1]; return v === undefined ? undefined : +v; };
    const val = (t: string, name = 'val') => tag(t).match(new RegExp(` w:${name}="([^"]*)"`))?.[1];
    const rtl = on(x, 'bidi'), above = on(settings, 'gutterAtTop'), spine = n('pgMar', 'gutter') ?? 0, gutter = above ? 0 : spine, high = n('pgMar', 'top') ?? 1440;
    const w = n('pgSz', 'w') ?? prev?.w ?? 11906, h = n('pgSz', 'h') ?? prev?.h ?? 16838;
    // Mirrored, Word's left is the inner side: the spine is on the right of an odd page in a book that opens from the right.
    let left = n('pgMar', 'left') ?? 1440, right = n('pgMar', 'right') ?? 1440;
    if (mirrored) { left += gutter; if (rtl) [left, right] = [right, left]; } else if (!above && on(x, 'rtlGutter')) right += gutter; else left += gutter;
    const heads: Section['heads'] = { header: { ...prev?.heads.header }, footer: { ...prev?.heads.footer } };
    for (const r of x.matchAll(/<w:(header|footer)Reference [^>]*>/g)) {
      const kind = (r[0].match(/ w:type="(\w+)"/)?.[1] ?? 'default') as HeadKind, id = r[0].match(/ r:id="([^"]+)"/)?.[1];
      if (id) heads[r[1] as 'header' | 'footer'][kind] = id;
    }
    const cols = x.match(/<w:cols\b[^>]*?(?:\/>|>[\s\S]*?<\/w:cols>)/)?.[0] ?? '';
    const each = [...cols.matchAll(/<w:col [^>]*>/g)].map((c) => ({ w: c[0].match(/ w:w="(\d+)"/)?.[1], space: c[0].match(/ w:space="(\d+)"/)?.[1] }));
    const uneven = /w:equalWidth="(?:0|false|off)"/.test(cols) && each.length > 1;
    const type = val('type'), end = doc.indexOf('</w:p>', m.index), text = doc.slice(from, end < 0 ? undefined : end).replace(/<[^>]*>/g, ''), wide = (text.match(/[\u3040-\u30ff\u3400-\u9fff\uf900-\ufaff]/g) ?? []).length, way = TURN[val('textDirection') ?? ''], turn = way && (way !== true && 2 * wide > (text.match(/\p{L}/gu) ?? []).length ? true : way);
    // A section's mark is before the text of its last paragraph.
    from = end < 0 ? doc.length : end;
    sections.push({
      start: type === 'continuous' && (!prev || (prev.w === w && prev.h === h && prev.turn === turn)) ? 'continuous' : type === 'oddPage' ? 'recto' : type === 'evenPage' ? 'verso' : 'page',
      w, h,
      // Below 0: the same distance, which a header does not push.
      top: above ? (high < 0 ? high - spine : high + spine) : high, bottom: n('pgMar', 'bottom') ?? 1440, left, right, header: n('pgMar', 'header') ?? 0, footer: n('pgMar', 'footer') ?? 0,
      cols: Math.max(1, Math.min(uneven ? each.length : n('cols', 'num') ?? 1, 100)), gap: (uneven ? each.slice(0, -1).reduce((a, c) => a + +(c.space ?? 0), 0) / (each.length - 1) : undefined) ?? n('cols', 'space') ?? 720,
      rtl, title: on(x, 'titlePg'), fmt: val('pgNumType', 'fmt'), ...((n('pgNumType', 'chapStyle') ?? 0) > 0 ? { chapter: { level: n('pgNumType', 'chapStyle')!, after: CHAPTER[val('pgNumType', 'chapSep') ?? ''] ?? '-' } } : {}), first: n('pgNumType', 'start'), heads,
      ...(uneven && new Set([...each.map((c) => c.w), ...each.slice(0, -1).map((c) => `s${c.space ?? 0}`)]).size > 2 && each.every((c) => +(c.w ?? 0) > 0) ? { widths: each.flatMap((c, i) => (i < each.length - 1 ? [+c.w!, +(c.space ?? 0)] : [+c.w!])) } : {}),
      ...(+(/<w15:footnoteColumns [^>]*w15:val="(\d+)"/.exec(x)?.[1] ?? 1) > 1 ? { noteCols: Math.min(20, +/<w15:footnoteColumns [^>]*w15:val="(\d+)"/.exec(x)![1]) } : {}),
      ruled: /w:sep="(?:1|true|on)"/.test(tag('cols')),
      ...frameOf(x),
      ...(turn ? { turn } : {}),
      ...(PAGE_ALIGN[val('vAlign') ?? ''] ? { align: PAGE_ALIGN[val('vAlign')!] } : {}),
      // Word's `start` is one less than the first number.
      ...((n('lnNumType', 'countBy') ?? 0) > 0 ? { numbers: `${n('lnNumType', 'countBy')}${n('lnNumType', 'start') ? ` from ${n('lnNumType', 'start')! + 1}` : ''} ${RESTART[val('lnNumType', 'restart') ?? ''] ?? 'page'}${n('lnNumType', 'distance') ? ` ${pt(n('lnNumType', 'distance')!)}` : ''}` } : {}),
      ...(/^(lines|linesAndChars|snapToChars)$/.test(val('docGrid', 'type') ?? '') && (n('docGrid', 'linePitch') ?? 0) > 0 ? { grid: n('docGrid', 'linePitch') } : {}),
    });
  }
  return { sections, mirrored };
}

// ---- Running heads ------------------------------------------------------------------------

type Side = 'left' | 'center' | 'right';
interface Head {
  /** The margin boxes by side: a declaration block, `content` first. The page's number format is still open in it. */
  boxes: Partial<Record<Side, { content: (fmt: string | undefined, chapter?: string) => string; css: Decls }>>;
  /** How high Word draws it on a page with this room across, twentieths of a point: a header taller than its margin pushes the text down. */
  height: (across: number) => number;
  /** The space above its first paragraph and one line of it. */
  lead: number;
  /** The element it is, when it holds more than the boxes do (heads.ts). */
  rich?: string;
  /** What did not go in with it. */
  lost: { pictures: number; box: boolean };
}

const counterIn = (what: 'page' | 'pages', fmt: string | undefined, chapter?: string) => {
  const style = listStyle(fmt);
  const c = `${chapter ? `string(${chapter}) ` : ''}counter(${what}${style ? `, ${style}` : ''})`;
  return fmt === 'numberInDash' ? `"- " ${c} " -"` : c;
};
/** A field's own number format: `PAGE \* ROMAN`. */
const SWITCH: Record<string, string> = { roman: 'lowerRoman', ROMAN: 'upperRoman', alphabetic: 'lowerLetter', ALPHABETIC: 'upperLetter', hebrew1: 'hebrew1', HEBREW1: 'hebrew1', hebrew2: 'hebrew2', Arabic: 'decimal', ArabicDash: 'numberInDash', DAF: 'daf' };

/** `adds`: the space below a paragraph and that above the next are both left, and not the larger alone. */
export function readHead(raw: string, styles: Styles, theme: Theme, sheet: Sheet, rich?: string, adds = false): Head {
  const xml = apart(headAsRead(withoutBoxes(raw))), tables = rowsOf(xml);
  const sides: Record<Side, { parts: ((fmt: string | undefined, chapter?: string) => string)[]; css?: Decls; paras: number }> = { left: { parts: [], paras: 0 }, center: { parts: [], paras: 0 }, right: { parts: [], paras: 0 } };
  const boxAt = xml.indexOf('<!--box-->');
  /** Its paragraphs: the height of a line of each, what stands on it, how wide its text is where it runs on one line, and the space around it. */
  const stand: { line: number; drawn: number; wide: number; before: number; after: number; quiet: boolean; auto: [boolean, boolean]; style?: string; row?: { from: number; min: number; cell: number; across?: number } }[] = [];
  // Fields nest, and may run on over paragraphs.
  const fields: { code: string; shown: boolean; done: boolean }[] = [];
  for (const m of xml.matchAll(PARA)) {
    const ppr = m[2].match(/^\s*<w:pPr>[\s\S]*?<\/w:pPr>/)?.[0] ?? '';
    const style = ppr.match(/<w:pStyle w:val="([^"]+)"/)?.[1];
    const own = readParaProps(ppr), p = merge<ParaProps>(styles.resolved(style).para, own);
    const text = [...m[2].matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((t) => t[1]).join('');
    const rtl = p.bidi === true || (p.bidi === undefined && /[\u0590-\u08ff]/.test(text));
    const start: Side = rtl ? 'right' : 'left', end: Side = rtl ? 'left' : 'right';
    const jc = ALIGN[p.jc ?? 'start'] ?? 'start';
    const base: Side = jc === 'center' ? 'center' : jc === 'end' ? end : start;
    // Tabs carry the text on to Word's center and far stops; with one stop named, to that one.
    const total = (m[2].slice(ppr.length).match(/<w:tab\/>/g) ?? []).length;
    const stop = (k: number): Side => { const s = p.stops?.filter((x) => x !== 'left')[k - 1]; return s === 'center' ? 'center' : s === 'right' ? end : k >= 2 || total === 1 ? end : 'center'; };
    let side = base, tabs = 0, largest = 0;
    const used = new Set<Side>();
    const put = (part: (fmt: string | undefined, chapter?: string) => string, css: Decls) => {
      const s = sides[side];
      if (!used.has(side)) { used.add(side); if (s.paras++) s.parts.push(() => '" "'); }
      s.parts.push(part);
      s.css ??= { ...css, direction: rtl ? 'rtl' : 'ltr' };
    };
    for (const r of m[2].slice(ppr.length).matchAll(RUN)) {
      const rpr = r[1].match(/^\s*<w:rPr>[\s\S]*?<\/w:rPr>/)?.[0] ?? '';
      const props = styles.run(style, rpr.match(/<w:rStyle w:val="([^"]+)"/)?.[1], readRunProps(rpr));
      const words = [...r[1].matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((t) => t[1]).join(''), script = scriptOfRun(words);
      const look = lookOf(props, /<w:rtl\/>|<w:cs\/>/.test(rpr) || /[\u0590-\u05ff]/.test(words) || (!!script && !script.east), theme, script);
      // The signs around a field have no size of their own.
      if (words.trim() || /<w:(tab|sym|drawing|pict|ptab)\b/.test(r[1])) largest = Math.max(largest, look.size);
      const css = () => { const { '--pagehtml-source-font': _, 'letter-spacing': spacing, 'font-weight': weight, 'font-style': slant, 'font-kerning': kern, color, ...d } = wholeRunCss(look); return { ...d, ...(spacing !== 'normal' ? { 'letter-spacing': spacing } : {}), ...(weight !== 'normal' ? { 'font-weight': weight } : {}), ...(slant !== 'normal' ? { 'font-style': slant } : {}), ...(kern !== 'none' ? { 'font-kerning': kern } : {}), ...(color !== '#000' ? { color } : {}) }; };
      for (const t of r[1].slice(rpr.length).matchAll(/<w:fldChar [^>]*w:fldCharType="(\w+)"[^>]*>|<w:instrText(?: [^>]*)?>([^<]*)<\/w:instrText>|<w:t(?: [^>]*)?>([^<]*)<\/w:t>|<w:tab\/>|<w:ptab [^>]*>|<w:(?:noBreakHyphen|br|cr)[ /][^>]*>/g)) {
        const top = fields[fields.length - 1];
        if (t[1] === 'begin') { fields.push({ code: '', shown: true, done: false }); continue; }
        if (t[2] !== undefined) { if (top) top.code += decode(t[2]); continue; }
        if (t[1] === 'separate' || t[1] === 'end') {
          if (top && !top.done) {
            top.done = true;
            const [name = '', arg = ''] = top.code.trim().match(/"[^"]*"|\S+/g) ?? [];
            const fmt = SWITCH[top.code.match(/\\\*\s*(\w+)/)?.[1] ?? ''];
            if (/^PAGE$/i.test(name)) { put((f, chapter) => counterIn('page', fmt ?? f, chapter), css()); top.shown = false; }
            else if (/^(NUMPAGES|SECTIONPAGES)$/i.test(name)) { put(() => counterIn('pages', fmt), css()); top.shown = false; }
            else if (/^STYLEREF$/i.test(name)) {
              const of = `p:${styles.idOf(arg.replace(/"/g, '')) ?? ''}`, string = /\\[nrsw]\b/i.test(top.code) ? sheet.chapter(of) : sheet.string(of);
              if (string) { put(() => `string(${string}${/\\l\b/.test(top.code) ? ', last' : ''})`, css()); top.shown = false; }
            }
          }
          if (t[1] === 'end') fields.pop();
          continue;
        }
        if (props.vanish || fields.some((f) => !f.done || !f.shown)) continue;
        if (t[0].startsWith('<w:tab')) { side = jc === 'start' || jc === 'justify' ? stop(++tabs) : side; if (jc !== 'start' && jc !== 'justify') put(() => '" "', css()); continue; }
        if (t[0].startsWith('<w:ptab')) { const a = t[0].match(/ w:alignment="(\w+)"/)?.[1]; side = a === 'center' ? 'center' : a === 'right' ? end : start; continue; }
        const words = t[3] !== undefined ? decode(t[3]) : /noBreakHyphen/.test(t[0]) ? '\u2011' : ' ';
        if (words) put(() => quoted(words), css());
      }
    }
    if (boxAt < 0 || m.index! < boxAt) {
      // A paragraph with nothing in it is as high as its mark.
      const own = lookOf(styles.run(style, undefined, largest ? {} : readRunProps(ppr.match(/<w:rPr>[\s\S]*?<\/w:rPr>/)?.[0] ?? '')), rtl, theme), line = p.lineRule === 'atLeast' && (p.line ?? 0) / 20 >= ((largest || 20) / 2) * singleLine(own.font) ? pt(p.line!) : lineHeight(p, own.font), size = (largest || own.size) * 10;
      // A picture stands on the line, and makes it as high as it is.
      const standing = m[2].replace(PLACED, ''), drawn = Math.max(0, ...[...standing.matchAll(/<wp:inline[ >][\s\S]*?<wp:extent [^>]*cy="(\d+)"/g)].map((x) => +x[1] / 635), ...[...standing.matchAll(/<v:shape [^>]*style="[^"]*?(?:^|[";])height:([\d.]+)pt/g)].map((x) => +x[1] * 20));
      // Letters of Arabic are joined, and narrower than those the guess is made for.
      const across = total || /<w:(?:ptab|br|framePr)\b/.test(m[2]) ? 0 : 20 * (textWidth(decode(text), size / 20) - 0.21 * (size / 20) * (text.match(/[\u0600-\u06ff]/g)?.length ?? 0)) + (p.indStart ?? 0) + (p.indEnd ?? 0);
      const at = tables.find((t) => m.index! > t.from && m.index! < t.to);
      const cell = at ? at.cells.filter((c) => c.from < m.index!).length : 0;
      stand.push({
        line: line.endsWith('pt') ? parseFloat(line) * 20 : +line * size, drawn, wide: across, before: spaceBefore(p), after: spaceAfter(p), quiet: !!p.contextual, auto: [!!p.autoBefore, !!p.autoAfter], style,
        ...(at ? { row: { from: at.from, min: at.min, cell, across: at.cells[cell - 1]?.across } } : {}),
      });
    }
  }
  const height = (across: number) => {
    /** The rows of tables, by the tallest cell so far: cells stand side by side. */
    const rows = new Map<number, { cell: number; now: number; most: number }>();
    const together = (a: (typeof stand)[number] | undefined, b: (typeof stand)[number] | undefined) => (a && b && a.row?.from === b.row?.from && a.row?.cell === b.row?.cell ? a : undefined);
    let sum = 0;
    for (const [i, q] of stand.entries()) {
      const last = together(stand[i - 1], q), next = together(stand[i + 1], q), alike = !!last && last.style === q.style;
      const room = q.row ? q.row.across : across, before = (alike && q.quiet) || (!last && q.auto[0] && (!i || q.row)) ? 0 : q.before, below = !last || (alike && last.quiet) ? 0 : last.after;
      // The width is a guess, there being no fonts here: a line is added where it is well over.
      const lines = room && q.wide > room * 1.15 ? Math.ceil(q.wide / room - 0.15) : 1;
      const tall = Math.max(q.line * lines, q.drawn) + (adds ? before + below : Math.max(before, below)) + (next || (q.auto[1] && q.row) ? 0 : q.after);
      if (!q.row) { sum += tall; continue; }
      const row = rows.get(q.row.from) ?? rows.set(q.row.from, { cell: -1, now: 0, most: q.row.min }).get(q.row.from)!;
      if (row.cell !== q.row.cell) { row.cell = q.row.cell; row.now = 0; }
      row.now += tall;
      row.most = Math.max(row.most, row.now);
    }
    for (const r of rows.values()) sum += r.most;
    return sum;
  };
  const boxes: Head['boxes'] = {};
  if (!rich) for (const k of ['left', 'center', 'right'] as const) {
    const s = sides[k];
    // Spaces alone are no head.
    if (!s.parts.some((x) => !/^"\s*"$/.test(x(undefined)))) continue;
    boxes[k] = { content: (fmt, chapter) => s.parts.map((x) => x(fmt, chapter)).join(' ').replace(/" "(?=")/g, ''), css: s.css! };
  }
  return { boxes, height, lead: (stand[0]?.before ?? 0) + (stand[0]?.line ?? 0), ...(rich ? { rich } : {}), lost: { pictures: placedIn(raw), box: boxAt >= 0 } };
}

/** The rows of the tables that stand in the head itself: where each is, how high it says it is, and where its cells start. A table in a cell is of its row. */
function rowsOf(xml: string): { from: number; to: number; min: number; cells: { from: number; across?: number }[] }[] {
  const out: { from: number; to: number; min: number; cells: { from: number; across?: number }[] }[] = [];
  let depth = 0, row: (typeof out)[number] | undefined;
  for (const m of xml.matchAll(/<(\/?)w:(tbl|tr|tc)(?: [^>]*)?>|<w:trHeight [^>]*w:val="(\d+)"|<w:tcW (?=[^>]*w:type="dxa")[^>]*w:w="(\d+)"/g)) {
    if (m[4]) { const c = depth === 1 && row?.cells.at(-1); if (c) c.across ??= +m[4] || undefined; continue; }
    if (m[3]) { if (row && depth === 1) row.min = +m[3]; continue; }
    if (m[2] === 'tbl') depth += m[1] ? -1 : 1;
    else if (depth === 1 && m[2] === 'tr') { if (!m[1]) row = { from: m.index!, to: xml.length, min: 0, cells: [] }; else if (row) { row.to = m.index!; out.push(row); row = undefined; } }
    else if (depth === 1 && !m[1]) row?.cells.push({ from: m.index! });
  }
  return out;
}

// ---- The plan -----------------------------------------------------------------------------

export interface PagePlan {
  /** The @page rules. */
  css: string;
  /** By section: the group it is laid out in; sections with nothing between them share one. */
  group: number[];
  groups: { outer: Decls; columns?: Decls; rtl: boolean }[];
  notices: Notice[];
}
/** Word's sizes differ by a hair between versions: 11906 and 11907 are A4. */
const near = (a: number, b: number) => Math.abs(a - b) <= 20;

/** `letters`: of each section, to find the one the document is mostly in. `head`: a header or footer by its relation. */
const PAGE_OWN = { 'align-content': 'start', '--pagehtml-line-numbers': 'none', 'writing-mode': 'horizontal-tb' };

/** The line above the footnotes, where the file draws one of its own: a paragraph with a border in place of Word's line. */
function noteRuleCss(xml: string, room?: (p: string) => { lead: number; all: number }): string[] {
  const p = /<w:footnote (?=[^>]*w:type="separator")[^>]*>([\s\S]*?)<\/w:footnote>/.exec(xml)?.[1] ?? '', top = /<w:pBdr>[\s\S]*?<w:top ([^>]*)\/>/.exec(p)?.[1];
  if (p.includes('<w:separator/>')) {
    // Word's own line takes a line of its paragraph, with the space around it and whatever stands under it. Ours is half a point, 4 points above the notes.
    if (!room || !/<w:footnote (?![^>]*w:type=)/.test(xml)) return [];
    // The line itself is written in the letters of the simple scripts, whatever the direction.
    const { lead, all } = room(p.replace(/<w:bidi(?: [^>]*)?\/>/g, '').replace(/<w:p(?: [^>]*)?(?<!\/)>(?:<w:pPr>)?/g, (m) => `<w:p><w:pPr><w:bidi w:val="0"/>${m.endsWith('<w:pPr>') ? '' : '</w:pPr>'}`)), above = Math.max(0, lead / 20 - 4.5), below = 4 + Math.max(0, all - lead) / 20;
    return Math.abs(above - 8) < 0.3 && below < 4.3 ? [] : [`@footnote { margin-top: ${pt(above * 20)}; padding-top: ${pt(below * 20)}; }`];
  }
  // Words in place of the line: often a row of underscores.
  const says = [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((m) => decode(m[1])).join('').trim();
  if (says && !top && !/<w:(drawing|pict|tbl)[ >]/.test(p)) {
    const at = (tag: string, k: string) => new RegExp(`<w:${tag} [^>]*?w:${k}="([^"]*)"`).exec(p)?.[1], pt2 = (v: string | undefined) => (+(v ?? 0) || 0) / 20, rtl = /<w:bidi(?:\/| w:val="(?:1|true|on)")/.test(p), jc = at('jc', 'val') ?? 'left';
    const size = +(/<w:r[ >][\s\S]*?<w:sz(?:Cs)? w:val="(\d+)"/.exec(p)?.[1] ?? 0) / 2, exact = at('spacing', 'lineRule') === 'exact' ? pt2(at('spacing', 'line')) : 0, side = jc === 'center' ? 'center' : /^(right|end)$/.test(jc) === rtl ? 'left' : 'right';
    return [`@footnote { margin-top: ${pt2(at('spacing', 'before'))}pt; border-top: none; padding-top: ${pt2(at('spacing', 'after'))}pt;${size ? ` font-size: ${size}pt;` : ''}${/<w:r[ >][\s\S]*?<w:b(?:Cs)?\/>/.test(p) ? ' font-weight: bold;' : ''}${exact ? ` line-height: ${exact}pt;` : ''} text-align: ${side}; content: ${contentCss([{ text: says }])}; }`];
  }
  if (!top || says) return [];
  const n = (tag: string, k: string) => +(new RegExp(`<w:${tag} [^>]*w:${k}="(\\d+)"`).exec(p)?.[1] ?? 0) / 20, of = (k: string) => new RegExp(`w:${k}="([^"]*)"`).exec(top)?.[1], color = of('color') ?? 'auto', val = of('val') ?? 'single';
  if (/^(nil|none)$/.test(val)) return [];
  const left = n('ind', 'left'), right = n('ind', 'right'), style = val === 'double' ? 'double' : val === 'dotted' ? 'dotted' : /dash/i.test(val) ? 'dashed' : 'solid';
  return [`@footnote { margin-top: ${n('spacing', 'before')}pt; border-top: ${+(of('sz') ?? 4) / 8 * (style === 'double' ? 3 : 1)}pt ${style} ${/^[0-9a-f]{6}$/i.test(color) ? `#${color}` : '#000'}; border-top-clip: 0 ${left}pt 1fr ${right}pt; padding-top: ${n('spacing', 'line')}pt; }`];
}

export function planPages(sections: Section[], mirrored: boolean, evenOdd: boolean, letters: number[], head: (id: string) => Head | undefined, more: { settings?: string; notes?: string; paper?: string; noteRoom?: (p: string) => { lead: number; all: number }; chapter?: (of: NonNullable<Section['chapter']>) => string | undefined } = {}): PagePlan {
  const says = (tag: string) => new RegExp(`<w:${tag}(?: w:val="(?:1|true|on)")?\\s*/>`).test(more.settings ?? ''), around = { header: !says('bordersDoNotSurroundHeader'), footer: !says('bordersDoNotSurroundFooter') };
  const n = sections.length;
  if (!n) return { css: '', group: [0], groups: [{ outer: {}, rtl: false }], notices: [] };
  const most = <T>(key: (s: Section, k: number) => T, of?: boolean[]) => { const sum = new Map<T, number>(); sections.forEach((s, k) => of && !of[k] || sum.set(key(s, k), (sum.get(key(s, k)) ?? 0) + (letters[k] ?? 0) + 0.01)); return [...sum].sort((a, b) => b[1] - a[1])[0][0]; };
  const size = most((s) => `${s.w} ${s.h}`).split(' ').map(Number);
  const sized = sections.map((s) => near(s.w, size[0]) && near(s.h, size[1]) && typeof s.turn !== 'number');
  const sidesOf = (sized.some(Boolean) ? most((s, k) => (sized[k] ? `${s.left} ${s.right}` : ''), sized) : '').split(' ').map(Number);
  const [left, right] = sidesOf.length === 2 ? sidesOf : [1440, 1440];

  // The kinds of page of each section: odd, even and the first.
  type Kind = { margin: string; border: string; own: Record<string, string>; boxes: Record<string, string> };
  const lost = { pictures: 0, box: false, boxLost: false };
  let carried = 0;
  const union = new Set<string>();
  const kindOf = (s: Section, k: number, which: HeadKind, even: boolean, first = false): Kind => {
    const boxes: Record<string, string> = {};
    if (s.noteCols) { boxes.footnote = `columns: ${s.noteCols}; column-gap: ${pt(s.gap)}`; union.add('footnote'); }
    const heights = { header: 0, footer: 0 };
    for (const part of ['header', 'footer'] as const) {
      const h = s.heads[part][which] !== undefined ? head(s.heads[part][which]!) : undefined;
      if (!h) continue;
      if (h.rich || Object.keys(h.boxes).length) heights[part] = (part === 'header' ? s.header : s.footer) + h.height(Math.max(0, s.w - s.left - s.right));
      lost.pictures += h.lost.pictures; if (h.lost.box) lost[h.rich ? 'boxLost' : 'box'] = true;
      if (h.rich) {
        // As far from the edge of the paper as Word puts it.
        const [name, side, from] = part === 'header' ? ['top-center', 'top', s.header] : ['bottom-center', 'bottom', s.footer];
        boxes[name] = `content: element(${h.rich}); vertical-align: ${side}${from ? `; padding-${side}: ${pt(from as number)}` : ''}`;
        union.add(name as string);
        carried++;
      }
      for (const [side, b] of Object.entries(h.boxes)) {
        const name = `${part === 'header' ? 'top' : 'bottom'}-${side}`;
        boxes[name] = `content: ${b.content(s.fmt, s.chapter && more.chapter?.(s.chapter))}; ${write(b.css)}`;
        union.add(name);
        carried++;
      }
    }
    // The text of a page on its side is as wide as the page is high: the same on each of them.
    if (typeof s.turn === 'number') for (const part of ['header', 'footer'] as const) for (const id of Object.values(s.heads[part])) { const h = head(id); if (h && (h.rich || Object.keys(h.boxes).length)) heights[part] = Math.max(heights[part], (part === 'header' ? s.header : s.footer) + h.height(Math.max(0, s.w - s.left - s.right))); }
    const top = s.top < 0 ? -s.top : Math.max(s.top, heights.header), bottom = s.bottom < 0 ? -s.bottom : Math.max(s.bottom, heights.footer);
    // Side margins of the page itself, when the width is the main one's, or on other paper; else the main one's, and the section's element makes the rest.
    const own = sized[k] && near(s.left + s.right, left + right);
    let [l, r] = !sized[k] ? [s.left, s.right] : own ? [s.left, left + right - s.left] : [left, right];
    if (even && mirrored) [l, r] = [r, l];
    const f = s.frame && s.frame.on !== (first ? 'rest' : 'first') ? s.frame : undefined;
    let border = '';
    if (f) {
      // From the text, the line goes around the heads too, unless the file says it does not (Word's own default).
      const text = { top: around.header && heights.header ? s.header : top, bottom: around.footer && heights.footer ? s.footer : bottom, left: l, right: r };
      border = (['top', 'right', 'bottom', 'left'] as const).map((side) => { const b = f.sides[side]; return b ? `--pagehtml-page-border-${side}: ${pt(Math.max(0, f.from === 'page' ? b.space * 20 : text[side] - (b.space + b.width) * 20))} ${+b.width.toFixed(3)}pt ${b.css} ${b.color};` : f.from === 'text' ? `--pagehtml-page-border-${side}: ${pt(text[side])} 0 none;` : ''; }).filter(Boolean).join(' ');
    }
    return { margin: `${pt(top)} ${pt(r)} ${pt(bottom)} ${pt(l)}`, border, own: { ...(s.align ? { 'align-content': s.align } : {}), ...(s.numbers ? { '--pagehtml-line-numbers': s.numbers } : {}), ...(typeof s.turn === 'number' ? { 'writing-mode': s.turn === 90 ? 'vertical-rl' : 'sideways-lr' } : {}) }, boxes };
  };
  const looks = sections.map((s, k) => ({ odd: kindOf(s, k, 'default', false), even: kindOf(s, k, evenOdd ? 'even' : 'default', true), ...((s.title || (s.frame && s.frame.on !== 'all')) && (k === 0 || s.start !== 'continuous') ? { first: kindOf(s, k, s.title ? 'first' : 'default', false, true) } : {}) }));
  const keys = looks.map((l, k) => JSON.stringify([l.odd, l.even, ...(sized[k] ? [] : [sections[k].w, sections[k].h])]));

  // A page has the look of the section that opens it. The next look starts on a page of its own.
  const at: number[] = [];
  sections.forEach((s, k) => at.push(k > 0 && s.start === 'continuous' ? at[k - 1] : k));
  const main = most((_s, k) => keys[at[k]]);
  // One whose first page is another has a name even where the rest is as the others are, and
  // another name than the one before it: its first page is the first of its name.
  const looksOf: string[] = [];
  let before0: string | undefined;
  for (const k of at) {
    if (looksOf[k] === undefined) {
      const { first, odd } = looks[k], own = k > 0 && first && JSON.stringify(first) !== JSON.stringify(odd) ? `${keys[k]}${JSON.stringify(first)}` : keys[k];
      looksOf[k] = own !== keys[k] && own === before0 ? `${own}2` : own;
      before0 = looksOf[k];
    }
  }
  const names = new Map<string, { name: string; k: number }>();
  for (const k of at) if (looksOf[k] !== main && !names.has(looksOf[k])) names.set(looksOf[k], { name: `section-${k + 1}`, k });
  const rules: string[] = [];
  const draw = (k: number, name: string, opens = false) => {
    const look = looks[k], paper = name ? (sized[k] ? '' : `size: ${pt(sections[k].w)} ${pt(sections[k].h)}; `) : `size: ${pt(size[0])} ${pt(size[1])}; `;
    const main0 = looks[keys.indexOf(main)].odd;
    const all = (kind: Kind, base?: Kind) => {
      // What the pages of a name do not say, they take from the document's.
      const under = base ? base.border : name ? main0.border : '', own = base?.own ?? (name ? main0.own : {});
      const parts = [
        ...(kind.margin !== base?.margin ? [`margin: ${kind.margin};`] : []),
        ...(kind.border !== under ? [`${under ? '--pagehtml-page-border: none; ' : ''}${kind.border}`.trim()] : []),
        ...Object.entries(PAGE_OWN).flatMap(([p, none]) => (kind.own[p] === own[p] ? [] : [`${p}: ${kind.own[p] ?? none};`])),
        ...[...union].filter((b) => (base ? kind.boxes[b] !== base.boxes[b] : name || kind.boxes[b])).map((b) => `@${b} { ${kind.boxes[b] ?? (b === 'footnote' ? 'columns: 1' : 'content: none')}; }`),
      ];
      return parts.join(' ');
    };
    rules.push(`@page ${name ? `${name} ` : ''}{ ${paper}${all(look.odd)} }`);
    const even = all(look.even, look.odd);
    if (even) rules.push(`@page ${name}:left { ${even} }`);
    // The document's first page is of its first section.
    const first = keys[0] === keys[k] && looks[0].first && all(looks[0].first, look.odd);
    if (first) rules.push(`@page ${name}:first { ${first} }`);
    const own = opens && look.first && all(look.first, look.odd);
    if (own) rules.push(`@page ${name}:nth(1 of ${name}) { ${own} }`);
  };
  draw(keys.indexOf(main), '');
  for (const [key, { name, k }] of names) draw(k, name, key !== keys[k]);

  const group: number[] = [], groups: PagePlan['groups'] = [];
  sections.forEach((s, k) => {
    const outer: Decls = {}, name = names.get(looksOf[at[k]])?.name;
    if (k > 0 && s.start !== 'continuous') outer['break-before'] = s.start;
    if (name) outer.page = name;
    if ((s.first ?? 0) > 0 && (k > 0 ? s.start !== 'continuous' : s.first !== 1)) outer['counter-set'] = `page ${s.first}`;
    // On a page of its own width the page says it; elsewhere the element does.
    const opener = sections[at[k]], sides = sized[at[k]] ? left + right : opener.left + opener.right, pageSides = near(opener.left + opener.right, sides) ? opener.left : left;
    if (s.w - s.left - s.right > 0) {
      const dl = s.left - pageSides, dr = s.right - (sides - pageSides);
      if (!near(dl, 0)) outer['margin-left'] = pt(dl);
      if (!near(dr, 0)) outer['margin-right'] = pt(dr);
    }
    // A page has the numbers of the section that opens it: another one on it that has none is not counted.
    if (opener.numbers && !s.numbers) outer['--pagehtml-line-count'] = 'none';
    const columns: Decls | undefined = s.cols > 1 ? { columns: `${s.cols}`, 'column-gap': pt(s.gap), ...(s.ruled ? { 'column-rule': '0.5pt solid' } : {}), ...(s.widths ? { '--pagehtml-column-widths': s.widths.slice(0, 2 * s.cols - 1).map(pt).join(' ') } : {}) } : undefined;
    const last = groups[groups.length - 1], { 'break-before': _, 'counter-set': _n, ...before } = last?.outer ?? {};
    if (last && !columns && !last.columns && s.start === 'continuous' && write(before) === write(outer)) { group.push(groups.length - 1); return; }
    groups.push({ outer, ...(columns ? { columns } : {}), rtl: s.rtl });
    group.push(groups.length - 1);
  });

  const notices: Notice[] = [];
  const tell = (level: Notice['level'], text: string) => notices.push({ level, text });
  const of = (f: (s: Section, k: number) => boolean) => sections.filter(f).length;
  if (carried) tell('ok', say('import.heads'));
  if (n > 1) tell('ok', say('import.sections', { count: n }));
  const later = of((s, k) => at[k] !== k && JSON.stringify(looks[k].odd.boxes) !== JSON.stringify(looks[at[k]].odd.boxes));
  if (later) tell('changed', say('import.later', { count: later }));
  const titles = of((s, k) => k > 0 && s.start === 'continuous' && s.title && (['header', 'footer'] as const).some((p) => s.heads[p].first !== s.heads[p].default));
  if (titles) tell('changed', say('import.titles', { count: titles }));
  const again = of((s, k) => s.first !== undefined && (s.first < 1 || (k > 0 && s.start === 'continuous')));
  if (again) tell('changed', say('import.again', { count: again }));
  const turned = of((s) => typeof s.turn === 'number'), stays = of((s) => s.turn === true);
  if (turned) tell('ok', say('import.turned', { count: turned }));
  if (stays) tell('changed', say('import.stays', { count: stays }));
  if (of((s) => !!s.frame && !s.frame.exact)) tell('changed', say('import.page-border'));
  if (of((s, k) => at[k] !== k && (s.align !== sections[at[k]].align || (s.numbers ?? sections[at[k]].numbers) !== sections[at[k]].numbers))) tell('changed', say('import.section-inside-page'));
  if (lost.pictures) tell('lost', say('import.head-images-lost'));
  if (lost.boxLost) tell('lost', say('import.head-boxes-lost'));
  if (lost.box) tell('changed', say('import.head-boxes-as-text'));
  const every = [...(more.paper ? [`background-color: ${more.paper};`] : []), ...(/<w:footnotePr>(?:(?!<\/w:footnotePr>)[\s\S])*<w:numRestart w:val="eachPage"/.test(more.settings ?? '') ? ['counter-reset: footnote;'] : []), ...noteRuleCss(more.notes ?? '', more.noteRoom)].join(' ');
  if (every) rules[0] = rules[0].replace('@page { ', `@page { ${every} `);
  return { css: rules.join('\n'), group, groups, notices };
}

// ---- In the document ----------------------------------------------------------------------

/**
 * The document's blocks, each marked with its section (`data-s`) and, in a table, with a break
 * Word has before it (`data-b`), put in the elements of their sections. The marks go.
 */
export function wrapSections(html: string, plan: PagePlan, sheet: Sheet): { html: string } {
  const groupOf = (xml: string) => { const s = xml.match(/ data-s="(\d+)"/)?.[1]; return s === undefined ? undefined : plan.group[+s]; };
  const out: { g: number; xml: string }[] = [];
  let g = 0, from = 0;
  /**
   * A list or a quotation that runs on into another section: a part of it in each, the numbers going on. The section may change
   * inside an item, before the list in it: that list goes on in an item like its own, with no marker and no words.
   */
  const cut = (xml: string): { g: number | undefined; xml: string }[] => {
    const open = xml.match(/^<(ol|ul|li|blockquote)\b[^>]*>/);
    if (!open || new Set([...xml.matchAll(/ data-s="(\d+)"/g)].map((m) => plan.group[+m[1]])).size < 2) return [{ g: groupOf(xml), xml }];
    const [head, tag] = open, close = `</${tag}>`, inner = xml.slice(head.length, -close.length), done: { g: number | undefined; xml: string }[] = [];
    let at = tag === 'li' ? groupOf(head) : undefined, part = '', n = +(head.match(/ start="(\d+)"/)?.[1] ?? 1) - 1, start = n + 1, end = 0;
    const again = () => (tag === 'ol' ? head.replace(/ start="\d+"/, '').replace('<ol', `<ol start="${start}"`)
      : tag === 'li' ? head.replace(/ (?:data-(?!s=)[\w-]+|id|value|style)="[^"]*"/g, '').replace(/ class="([^"]*)"/, (_all, c: string) => { const left = c.split(' ').filter((x) => !/^n\d+$/.test(x)); return left.length ? ` class="${left.join(' ')}"` : ''; }).replace(/>$/, ' style="list-style-type:none;margin-top:0;margin-bottom:0;break-before:auto">')
      : head);
    const flush = () => { if (part) done.push({ g: at, xml: (done.length ? again() : head) + part + close }); part = ''; };
    for (const [c, d] of topLevel(inner)) {
      part += inner.slice(end, c);
      end = d;
      const child = inner.slice(c, d);
      if (tag === 'ol') n = +(child.match(/^<li[^>]* value="(\d+)"/)?.[1] ?? n + 1);
      for (const piece of cut(child)) {
        if (piece.g !== undefined && piece.g > (at ?? -1)) { if (at !== undefined) flush(); at = piece.g; }
        if (!part) start = n;
        part += piece.xml;
      }
    }
    part += inner.slice(end);
    flush();
    return done;
  };
  const add = (xml: string, to: number | undefined) => { g = Math.max(g, to ?? g); out.push({ g, xml }); };
  for (const [a, b] of topLevel(html)) {
    if (a > from) add(html.slice(from, a), undefined);
    from = b;
    let xml = html.slice(a, b);
    const table = xml.startsWith('<table') && xml.match(/ data-s="\d+"(?: data-b="([\w-]+)")?/)?.[1];
    if (table) xml = / style="/.test(xml.slice(0, xml.indexOf('>'))) ? xml.replace(' style="', ` style="break-before:${table};`) : xml.replace('<table', `<table style="break-before:${table}"`);
    for (const piece of cut(xml)) add(piece.xml, piece.g);
  }
  if (from < html.length) add(html.slice(from), undefined);

  let made = '';
  for (let i = 0; i < out.length;) {
    let j = i;
    while (j < out.length && out[j].g === out[i].g) j++;
    const { outer, columns, rtl } = plan.groups[out[i].g] ?? { outer: {}, rtl: false };
    let inner = '';
    if (columns) {
      const cls = sheet.section(columns);
      // Columns run from the side of their element; the blocks in it keep their own direction, and what is in a table its table's.
      const ltr = (xml: string) => xml.replace(/<(p|h[1-6]|li|ol|ul|aside|blockquote|div|table)((?: [^>]*)?)>/g, (all, t: string, attrs: string) => (/ dir="/.test(attrs) ? all : `<${t}${attrs} dir="ltr">`));
      const own = (xml: string) => (rtl ? xml.replace(/^((?:(?!<table)[\s\S])*(?:<table[^>]*>)?)([\s\S]*<\/table>)?([\s\S]*)$/, (_all, a: string, table: string | undefined, b: string) => ltr(a) + (table ?? '') + ltr(b)) : xml);
      inner = `<div class="${cls}"${rtl ? ' dir="rtl"' : ''}>${out.slice(i, j).map((e) => own(e.xml)).join('')}</div>`;
    } else inner = out.slice(i, j).map((e) => e.xml).join('');
    const cls = sheet.section(outer);
    made += cls ? `<div class="${cls}">${inner}</div>` : inner;
    i = j;
  }
  return { html: made.replace(/ data-[sb]="[^"]*"/g, '') };
}
