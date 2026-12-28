// Word (.docx) → HTML with mammoth, plus what mammoth drops.
//
// mammoth maps by style and meaning, so paragraph direction (w:bidi), alignment (w:jc)
// and page breaks never reach the HTML. To put them back without guessing by position,
// a pre-pass writes an invisible marker run ⟦n⟧ at the start of every paragraph in
// document.xml, footnotes.xml and endnotes.xml; mammoth converts the marked copy, and
// each marker is then replaced by the attributes read for paragraph n.
// How runs and paragraphs look goes in a sheet made from the file (text.ts).
import { runs, silentIn } from './silent';
import { BODY_JOINS } from './typography';
import { Forms } from './forms';
import { wordSources, Works } from './works';
import { Review, wasAttr, type Former } from './review';
import mammoth from 'mammoth/lib/index.js';
import { BOX_CLOSE, boxAt, boxCss, boxesInPlace, boxRanges, drawingsAsText, putOnPage, withoutBoxes, type OnPage } from './onpage';
import { asMammothReads, inspect, lettersOf, markPictures, picturesNumbered, besideNotices, restoreImages, type Drawn, type Notice, type Parts } from './inspect';
import { beside, readFrame, type Area, type Beside } from './beside';
import { readDaf } from './daf';
import { readLast } from './last';
import { cutHeads, headsInBody, HEAD_MARK } from './heads';
import { notesInPlace } from './notes';
import { mathsIn, mathsOut } from './omml';
import { breaksOf, columnOf, planPages, readHead, readSections, sectionEnds, sectionsJoined, splitBreaks, wrapSections, type Section } from './page';
import { WordTableStyles } from './tablelook';
import { restoreTables } from './tables';
import { cssColor, markTheme } from './theme';
import { bare, HAN_BODY, charCss, charLook, lookOf, NEAR_LINE, ofBlock, paraCss, pt, runCss, scriptOfRun, styleCss, Sheet, spaceAfter, spaceBefore, standIn, Theme, type Decls, type Look, type Placed, wasCss, write, type RunScript } from './text';
import { cssBorder, formatNumber, listStyle, merge, noteNumbering, num, Numbering, onOff, type NumberPlace, readParaProps, readRunProps, Styles, tabStops, type ParaProps, type RunProps } from './word';
import { Numbers, olNumbers } from './number';
import { tableLooks } from './cells';
import { type FileDetails } from '../../document/src/details';
import { blockIdOf } from '../../document/src/blockid';
import { counterName } from '../../document/src/contents';
import { FileError } from '../../document/src/parse';
import { headingLevel } from '../../document/src/content';
import { say, worded } from '../../document/src/words';
import { closes, wholeRows, ALIGN, apart, bookmarksIntoCells, bookmarksIntoText, boxes, checkboxes, readings, rubies, ownMarks, flat, PARA, RUN, unread, whole } from './xml';
import { TooLarge, Zip } from './zip';
import { carriedFonts, type CarriedFont } from './fonts';

export interface ImportReport {
  paragraphs: number;
  restoredOnBlocks: number;
  strayMarkers: number;
  rtlParagraphs: number;
  directionFrom: Record<string, number>;
  pageBreaks: number;
  /** What the book leaves out or changes, and what was put back (inspect.ts). */
  notices: Notice[];
  /** Share of Word's letters that reached the book. */
  coverage: number;
  /** mammoth's own messages, as it wrote them. */
  warnings: string[];
}

export interface Converted {
  html: string;
  /** The file's sheet: its page, what its paragraphs share, and a class for every other look. */
  css: string;
  /** The file has the changes made in it recorded: `<meta name="pagehtml-track" content="on">`. */
  track?: true;
  /** What the file says of itself (`docProps/core.xml`), for the `head`. Its author is left out: Word fills that in by itself, and a file is passed on. */
  details?: FileDetails;
  /** The fonts the file itself holds, by the names its text calls them. Whether they may go on into another file is for whoever writes it. */
  fonts: CarriedFont[];
  report: ImportReport;
}

/** A paragraph with nothing that is seen in it. */
const NOTHING = /^(?![\s\S]*(?:<w:t[ >]|<w:tab\/>|<w:drawing|<w:pict|<w:object|<mc:Alt|<w:br|<w:sym |<m:oMath|<w:(?:foot|end)note(?:Ref|Reference)\b))/;

interface Facts {
  /** The style it is set in, as the sheet knows it. */
  style: string;
  bidi: boolean;
  dirSource: 'paragraph' | 'style' | 'text' | 'ltr';
  /** A break Word has before it: its own, or one that ends the paragraph before. */
  breakBefore?: 'page' | 'column';
  /** Nothing but a break, which the next one has. */
  onlyBreak: boolean;
  /** Its section, when it is in the text itself (not in a note or a text box), and whether it is in a table. */
  section?: number;
  inTable: boolean;
  /** The number of the frame it is in (w:framePr). */
  frame?: number;
  /** How Word draws it (text.ts). */
  para: ParaProps;
  look: Look;
  place: Placed;
  /** No text, picture or break: Word gives it a line. */
  empty: boolean;
  /** All its text is hidden, and its mark too: it is on no page. */
  hide?: true;
  /** How it was set before a tracked change of that. */
  was?: { by: Former; style: string; para: ParaProps; look: Look; place: Placed; level: number | null; bidi: boolean };
  /** Its end was put in or taken out, as attributes. */
  end: string;
  /** Word's lasting id of the paragraph (w14:paraId): the first that has it keeps it. */
  blockId?: string;
  /** Heading level, from a style named Heading/כותרת N, an outline level, or the look. */
  level: number | null;
  /** Word's number format, for a list paragraph. */
  listFmt?: string;
  /** What Word draws before it, how, and whether its list is one an `ol` numbers by itself. */
  number?: NumberPlace & { numId: string; look: Decls; plain: boolean };
  /** A line of Word's own table of contents (styles "toc N", "TOC Heading"). */
  toc: boolean;
}

const styleMap = [
  // The style's class says it is bold: an element inside would hold on where the writer took the bold off.
  "r[style-name='Strong'] =>",
  "p[style-name='Title'] => h1:fresh",
  "p[style-name='Quote'] => blockquote > p:fresh",
  "p[style-name='Intense Quote'] => blockquote > p:fresh",
  'u => u',
  // mammoth's own map stops at a list's fifth level; Word has nine. A heading is one before it is an item, as in that map.
  ...[1, 2, 3, 4, 5, 6].flatMap((n) => [`p.Heading${n} => h${n}:fresh`, `p[style-name='Heading ${n}'] => h${n}:fresh`]),
  ...[6, 7, 8, 9].flatMap((n) => (['ul', 'ol'] as const).map((list) => `p:${list === 'ul' ? 'un' : ''}ordered-list(${n}) => ${'ul|ol > li > '.repeat(n - 1)}${list} > li:fresh`)),
];

// A run's class and language are carried through mammoth by private-use characters, written
// as runs of their own around the run: OPEN, the number of its attributes, MID, the run, CLOSE.
interface Around { open: string; close: string }
const OPEN = '\ue000';
const MID = '\ue001';
const CLOSE = '\ue002';

const NOT_A_PLAIN_RUN = /<w:drawing|<w:pict|<mc:AlternateContent|<w:object|<w:p[ >]/;
const HEB = /[\u0590-\u05FF\uFB1D-\uFB4F]/;
const runText = (run: string) => [...run.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((m) => m[1]).join('');
const letterCount = (t: string) => (t.replace(/&(?:\w+|#\w+);/g, ' ').match(/\p{L}/gu) ?? []).length;

// The direction a reader expects from the text itself: right to left when at least two
// thirds of the strong letters are Hebrew or Arabic (PureWrite's ParagraphDirection rule).
function textDirection(inner: string): boolean | undefined {
  const text = runText(inner);
  const rtl = (text.match(/[\u0590-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFF]/g) || []).length;
  const ltr = (text.match(/[A-Za-z\u00C0-\u024F\u0370-\u03FF\u0400-\u04FF]/g) || []).length;
  if (!rtl && !ltr) return undefined;
  return rtl * 3 >= (rtl + ltr) * 2;
}

/** [start, end) offsets of the tables in a part, so a cell's paragraph is known as one. */
function tableRanges(xml: string): [number, number][] {
  const out: [number, number][] = [];
  let depth = 0;
  let from = 0;
  for (const m of xml.matchAll(/<w:tbl>|<\/w:tbl>/g)) {
    if (m[0] === '<w:tbl>') { if (depth++ === 0) from = m.index!; }
    else if (depth > 0 && --depth === 0) out.push([from, m.index!]);
  }
  return out;
}
/** The cells of rows of an exact height that hold one paragraph of text: Word cuts what is past the row, and a row of the format grows with it. */
function exactCells(xml: string): { from: number; to: number; room: number }[] {
  const out: { from: number; to: number; room: number }[] = [];
  if (!xml.includes('w:hRule="exact"')) return out;
  for (const row of xml.matchAll(/<w:tr(?: [^>]*)?>(?:(?!<w:tr[ >]|<\/w:tr>)[\s\S])*<\/w:tr>/g)) {
    const h = /<w:trHeight (?=[^>]*w:hRule="exact")[^>]*w:val="(\d+)"/.exec(row[0])?.[1];
    if (!h || +h <= 0) continue;
    for (const c of row[0].matchAll(/<w:tc(?: [^>]*)?>(?:(?!<\/w:tc>)[\s\S])*<\/w:tc>/g)) {
      if ((c[0].match(/<w:p[ >/]/g)?.length ?? 0) === 1 && !NOT_A_PLAIN_RUN.test(c[0].replace(/<w:p[ >]/, ''))) out.push({ from: row.index! + c.index!, to: row.index! + c.index! + c[0].length, room: +h });
    }
  }
  return out;
}

/** A paragraph as it is seen in a row of `room` twentieths of a point: what is cut is taken from the space below it, then above it, then of the line. */
function fitRow(p: ParaProps, size: number, room: number): void {
  const by = p.lineRule === 'exact' || p.lineRule === 'atLeast', line = by ? p.line ?? 240 : size * 20 * 1.15 * ((p.line ?? 240) / 240), before = spaceBefore(p);
  if (!line || before + line + spaceAfter(p) <= room) return;
  Object.assign(p, { autoBefore: false, autoAfter: false, after: Math.max(0, room - before - line), before: Math.max(0, Math.min(before, room - line)) });
  if (line > room) Object.assign(p, { line: room, lineRule: 'exact' });
}

const inRanges = (ranges: [number, number][], at: number) => ranges.some(([a, b]) => at > a && at < b);

const mode = (hist: Map<number, number>, fallback: number) => {
  let best = fallback;
  let most = -1;
  for (const [k, v] of hist) if (v > most) { most = v; best = k; }
  return best;
};

interface Summary {
  /** Its mark is deleted in a tracked change: its words stand in the paragraph after it. */
  joins?: true;
  /** Right to left, by Word's own setting, its style's or the text. */
  rtl: boolean;
  style?: string;
  para: ParaProps;
  level: number | null;
  inTable: boolean;
  /** In a text box: a large line there is a banner, not the head of what follows. */
  boxed: boolean;
  /** Of a running head, which stands after the text while it is converted (heads.ts). */
  head: boolean;
  /** In a box that stands on the page or beside the text (onpage.ts): no part of the text around it. */
  inBox: boolean;
  /** Next to the paragraph before it, with no edge of a table, a cell or a note between. */
  follows: boolean;
  letters: number;
  bold: number;
  sizeSum: number;
  list: boolean;
  toc: boolean;
}

export interface WordFindings {
  headingsByStyle: number;
  headingsByLook: number;
  headingStyles: Set<string>;
  classedRuns: number;
  fonts: Map<string, string>;
  tabs: number;
  hidden: number;
  lettered: number;
  numberedHeadings: number;
  wordToc: number;
  pageRefs: number;
  /** Text with its reading beside it, letters that open a paragraph large, frames, cells written sideways, lines that are not plain ones. */
  /** Letters mirrored under themselves, with depth, or filled from one color to another. */
  effects: number;
  /** Characters the author kept out of the spelling check (`noProof`). */
  unproofed: number;
  /** What the file has and the format does not, that nothing else tells of (silent.ts). */
  silent: Notice[];
  dropCaps: number;
  frames: number;
  /** Frames that stand beside the text. */
  framed: number;
  vertical: number;
  /** Sections whose whole page is written from top to bottom, and are not here. */
  /** The page has a picture or a pattern behind it. */
  behind: boolean;
  /** Paragraphs whose bullet is a picture. */
  pictureBullets: number;
  fancyLines: number;
  /** Numbers written as Word's text, in a form the format does not count in. */
  written: number;
  /** Boxes to tick, of either of Word's kinds. */
  checkboxes: number;
  /** Fields to fill, and controls that hold more than a paragraph. */
  fields: number;
  works?: Works;
  wideFields: number;
  /** Letters of Word's table of contents, which goes. */
  /** Numbers of captions (SEQ). */
  counts: number;
  /** Tracked changes of a look that came with it. */
  looks: number;
}

/** Chinese or Japanese text in a part of a Word file. */
const HAN = /<w:t(?: [^>]*)?>[^<]*[\u3040-\u30ff\u3400-\u9fff\uf900-\ufaff]/;

/** A Word file that Word itself would not open. */
class Broken extends FileError { constructor() { super(say('import.broken')); } }

const RUN_PROPS = /^\s*<w:rPr>[\s\S]*?<\/w:rPr>/;
/** What a run's properties come to in a paragraph of some style. */
interface RunLook { char?: string; own: Readonly<RunProps>; props: Readonly<RunProps>; look: (complex: boolean, script: RunScript | undefined) => Readonly<Look> }

async function markParagraphs(docx: ArrayBuffer) {
  const zip = Zip.open(docx);
  for (const n of zip.names) if (/^word\/\w+\.xml$/.test(n) && !closes(zip.text(n)!)) throw new Broken();
  const maths = mathsOut(zip), carried = carriedFonts(zip), theme = new Theme(zip.text('word/theme/theme1.xml'), carried), named = markTheme(zip), onPage = putOnPage(zip, theme), rich = headsInBody(zip);
  const hyphens = onOff(zip.text('word/settings.xml') ?? '', 'autoHyphenation') === true;
  // Where words are parted nowhere, a paragraph that forbids it says nothing.
  if (!hyphens) for (const n of zip.names.filter((x) => /^word\/\w+\.xml$/.test(x))) { const x = zip.text(n)!; if (x.includes('<w:suppressAutoHyphens')) zip.set(n, x.replace(/<w:suppressAutoHyphens(?: [^>]*)?\/>/g, '')); }
  const stylesXml = zip.text('word/styles.xml') ?? '', styles = new Styles(stylesXml);
  const numbering = new Numbering(zip.text('word/numbering.xml'));
  const settings = zip.text('word/settings.xml') ?? '';
  const sheet = new Sheet();
  /** The elements around runs, by the number their marker carries. */
  const runAttrs: Around[] = [];
  const review = new Review(zip.text('word/comments.xml'), zip.text('word/commentsExtended.xml'), zip.text('word/_rels/comments.xml.rels'), zip.text('word/numbering.xml'));
  const runKeys = new Map<string, number>(), forms = new Forms();
  const known = wordSources(zip.names.filter((n) => /^customXml\/item\d+\.xml$/.test(n)).map((n) => zip.text(n) ?? '')), works = new Works(forms, known.sources, known.style);
  /** What each reference to a page points at. */
  const pageRefs: string[] = [];
  // Word 2013 and on, and earlier files unless they say otherwise, take the larger of the
  // spaces two paragraphs ask for between them, as CSS does; the rest add them.
  const adds = /<w:doNotUseHTMLParagraphAutoSpacing(?: w:val="(?:1|true|on)")?\s*\/>/.test(settings);
  const facts: Facts[] = [];
  const original: Record<string, string> = {};
  const clean: Record<string, string> = {};
  const found: WordFindings = { silent: silentIn(zip, zip.text('word/_rels/document.xml.rels') ?? ''), unproofed: 0, behind: false, headingsByStyle: 0, headingsByLook: 0, headingStyles: new Set(), classedRuns: 0, fonts: new Map(), tabs: 0, hidden: 0, lettered: 0, numberedHeadings: 0, wordToc: 0, pageRefs: 0, effects: 0, dropCaps: 0, frames: 0, framed: 0, vertical: 0, pictureBullets: 0, fancyLines: 0, written: 0, checkboxes: 0, fields: 0, wideFields: 0, counts: 0, looks: 0 };
  // A file has tens of thousands of runs and a few hundred sets of properties: each set is read once in a style, and its looks are made once. No one writes in what is kept.
  const reads = new Map<string, { char?: string; own: Readonly<RunProps> }>(), drawn = new Map<string | undefined, Map<string, RunLook>>();
  const drawnOf = (rpr: string, style: string | undefined) => {
    let of = drawn.get(style);
    if (!of) drawn.set(style, (of = new Map()));
    const hit = of.get(rpr);
    if (hit) return hit;
    let read = reads.get(rpr);
    if (!read) reads.set(rpr, (read = { char: rpr.match(/<w:rStyle w:val="([^"]+)"/)?.[1], own: Object.freeze(readRunProps(rpr)) }));
    const props = Object.freeze(styles.run(style, read.char, read.own)), looks = [new Map<RunScript | undefined, Readonly<Look>>(), new Map<RunScript | undefined, Readonly<Look>>()];
    const look = (complex: boolean, script: RunScript | undefined) => {
      const of = looks[+complex], had = of.get(script);
      if (had) return had;
      const made = Object.freeze(lookOf(props, complex, theme, script));
      of.set(script, made);
      return made;
    };
    const out: RunLook = { ...read, props, look };
    of.set(rpr, out);
    return out;
  };
  /**
   * What a run says itself, as a look no text has: a paragraph whose mark is deleted in a tracked change goes on into the next
   * once the change is accepted, and what its text says must be written on it, also where the paragraph looks the same.
   */
  const saidOf = (run: string, complex: boolean): Partial<Look> => {
    const p = readRunProps(run.match(/^\s*<w:rPr>[\s\S]*?<\/w:rPr>/)?.[0] ?? '');
    return {
      ...((complex ? p.csSize ?? p.size : p.size) ? { size: -1 } : {}), ...((complex ? p.csFont ?? p.font : p.font) ? { font: '' } : {}), ...(p.color ? { color: '' } : {}),
      ...((complex ? p.csBold : p.bold) ? { bold: false } : {}), ...((complex ? p.csItalic : p.italic) ? { italic: false } : {}),
    };
  };
  const runInfo = (run: string, style: string | undefined) => {
    const rpr = run.match(RUN_PROPS)?.[0] ?? '', { char, own, props, look } = drawnOf(rpr, style);
    const text = runText(run);
    const script = scriptOfRun(text);
    const complex = /<w:rtl\/>|<w:cs\/>/.test(rpr) || HEB.test(text) || (!!script && !script.east);
    return {
      hidden: props.vanish === true,
      complex,
      /** Its character style, when the file has it. */
      char: styles.has(char) ? char : undefined,
      /** As it would be without its character style. */
      plainLook: () => (char ? lookOf(styles.run(style, undefined, own), complex, theme, script) : look(complex, script)),
      props,
      look: look(complex, script),
      text,
      letters: letterCount(text),
      font: complex ? props.csFont ?? props.font : props.font ?? props.csFont,
      size: (complex ? props.csSize ?? props.size : props.size) ?? 20,
      bold: (complex ? props.csBold ?? props.bold : props.bold) === true,
    };
  };

  // Which list a paragraph is in is written on it (inList), so the styles a list names say nothing more.
  const lists = zip.text('word/numbering.xml');
  if (lists) zip.set('word/numbering.xml', lists.replace(/<w:pStyle [^>]*\/>/g, ''));

  const names = ['word/document.xml', 'word/footnotes.xml', 'word/endnotes.xml'];
  const xmls: Record<string, string> = {};
  const pictures: Drawn[] = [];
  for (const name of names) {
    const text = zip.text(name), xml = text && tableLooks(wholeRows(sectionsJoined(text)), stylesXml, styles);
    // The formatting before a tracked change of it is not what Word shows.
    if (xml !== undefined) {
      xmls[name] = markPictures(bookmarksIntoCells(bookmarksIntoText(review.mark(apart(checkboxes(works.mark(forms.mark(ownMarks(readLast(readDaf(flat(readings(review.looks(xml))))))))))))), pictures, (name) => theme.color(name));
      if (name === names[0]) xmls[name] = works.lines(splitBreaks(xmls[name]), (ppr) => { const n = /^index ([1-9])$/i.exec(styles.name(/<w:pStyle w:val="([^"]+)"/.exec(ppr)?.[1]) ?? '')?.[1]; return n ? +n : undefined; }, (id, shown) => `${REF_OPEN}${pageRefs.push(id) - 1}${REF_MID}${shown}${REF_CLOSE}`);
      original[name] = xml;
      const of = (re: RegExp) => (xml.match(re) ?? []).length;
      found.checkboxes += of(/<w14:checkbox[ >]|<w:checkBox>/g);
      found.effects += of(/<w14:reflection [^>]*w14:stA="[1-9]|<w14:bevel[TB] [^>]*w14:w="[1-9]|<w14:textFill\b[^>]*>\s*<w14:gradFill/g);
      found.unproofed += unproofedIn(xml);
      found.dropCaps += of(/<w:framePr [^>]*w:dropCap="(?:drop|margin)"/g);
      found.frames += of(/<w:framePr (?![^>]*w:dropCap="(?:drop|margin)")/g);
      found.behind ||= /<w:background [^>]*[^/]>[\s\S]*?<\/w:background>/.test(xml);
      found.vertical += of(/<w:textDirection w:val="(?!lrTb"|lr"|tb"|btLr"|tbRl"|tbRlV")/g);
    }
  }

  // Paragraphs in the styles of Word's table of contents are one only when the file has the field
  // that makes it, or the frame Word puts around it: without either, they are text the writer typed.
  const hasToc = /<w:instrText[^>]*>\s*TOC\b|w:instr="\s*TOC\b|<w:docPartGallery w:val="Table of Contents"/.test(original[names[0]] ?? '');

  /** What a paragraph with these properties has, its style's and its list's included. */
  const paraOf = (ppr: string) => {
    const style = ppr.match(/<w:pStyle w:val="([^"]+)"/)?.[1];
    const own = readParaProps(ppr);
    const styled = styles.resolved(style).para;
    const merged = merge<ParaProps>(styled, own);
    // A list level's indents stand over the style's when the paragraph itself is put in the
    // list, and under them when its style is (ECMA-376, §17.9.23).
    const lvl = merged.numId && merged.numId !== '0' ? numbering.para(merged.numId, numbering.level(merged.numId, merged.ilvl, style)) : {};
    const ind: ParaProps = { indStart: lvl.indStart, indEnd: lvl.indEnd, indFirst: lvl.indFirst, tabList: lvl.tabList };
    const para = own.numId ? merge<ParaProps>(styled, ind, own) : merge<ParaProps>(ind, merged);
    return { style, own, para };
  };
  const levelOf = (style: string | undefined, own: ParaProps, para: ParaProps): number | null => {
    const named = headingLevel(styles.name(style) ?? '');
    const outline = own.outline ?? para.outline;
    return named ? named : outline !== undefined && outline < 6 ? outline + 1 : null;
  };

  // Pass 1: what each paragraph is, and the body size and indent of each part.
  const summaries: Record<string, Summary[]> = {};
  const baseSize: Record<string, number> = {};
  // How much of each style's text is in Hebrew, and how many of its paragraphs run right to left:
  // CSS has one font and one size for a style where Word has one for each script.
  const scripts = new Map<string, { complex: number; simple: number; rtl: number; ltr: number }>();
  const script = (key: string) => scripts.get(key) ?? scripts.set(key, { complex: 0, simple: 0, rtl: 0, ltr: 0 }).get(key)!;
  for (const [name, xml] of Object.entries(xmls)) {
    const tables = tableRanges(xml);
    const sizes = new Map<number, number>();
    const list: Summary[] = (summaries[name] = []);
    let end = -1;
    const boxes = xml.indexOf('<!--box-->'), headsAt = xml.indexOf(HEAD_MARK), put = boxRanges(xml);
    let outer = -1;
    const exact = exactCells(xml);
    for (const m of xml.matchAll(PARA)) {
      const inner = m[2];
      const ppr = inner.match(/^\s*<w:pPr>[\s\S]*?<\/w:pPr>/)?.[0] ?? '';
      const { style, own, para } = paraOf(ppr);
      // The rest of a paragraph a break cut in two.
      if (breaksOf(ppr).goesOn) Object.assign(para, { indFirst: 0, before: 0, autoBefore: false });
      const level = levelOf(style, own, para);
      const toc = hasToc && /^toc (?:\d+|heading)$/i.test(styles.name(style) ?? '');
      const rtl = bidiValue(ppr) === true || (bidiValue(ppr) === undefined && para.bidi === true) || textDirection(inner) === true;
      const uses = script(`p:${styles.paraId(style)}`);
      uses[rtl ? 'rtl' : 'ltr']++;
      const inBox = inRanges(put, m.index!);
      // The text goes on past a box as if it were not there.
      const since = (from: number) => (put.length ? withoutBoxes(xml.slice(from, m.index!)) : xml.slice(from, m.index!));
      if (!inBox && outer >= 0) end = outer;
      const inHead = headsAt >= 0 && m.index! > headsAt && (boxes < 0 || m.index! < boxes);
      const s: Summary = { head: inHead, ...(review.endOf(ppr).startsWith(' data-pagehtml-end="del"') ? { joins: true as const } : {}), rtl, style, para, inBox, level: level && level <= 6 && !toc && !inHead ? level : null, inTable: inRanges(tables, m.index!), boxed: inBox || (boxes >= 0 && m.index! > boxes), letters: 0, bold: 0, sizeSum: 0, list: !!para.numId && para.numId !== '0', toc, follows: end >= 0 && !/<w:tbl>|<\/?w:tc>|<\/w:tbl>|<\/w:(?:foot|end)note>|<!--(?:box|head|tb|\/tb)-->/.test(since(end)) };
      end = m.index! + m[0].length;
      if (!inBox) outer = end;
      let tall = 0;
      for (const r of inner.slice(ppr.length).matchAll(RUN)) {
        if (NOT_A_PLAIN_RUN.test(r[1])) continue;
        const info = runInfo(r[1], style);
        if (!info.hidden && r[1].includes('<w:t')) tall = Math.max(tall, info.size);
        if (info.hidden || !info.letters) continue;
        s.letters += info.letters;
        uses[info.complex ? 'complex' : 'simple'] += info.letters;
        if (info.char !== undefined) script(`c:${info.char}`)[info.complex ? 'complex' : 'simple'] += info.letters;
        if (info.bold) s.bold += info.letters;
        s.sizeSum += info.size * info.letters;
        if (!s.level && !inHead) sizes.set(info.size, (sizes.get(info.size) ?? 0) + info.letters);
      }
      const cell = exact.length ? exact.find((c) => m.index! > c.from && m.index! < c.to) : undefined;
      if (cell) fitRow(para, tall / 2, cell.room);
      list.push(s);
    }
    baseSize[name] = mode(sizes, 24);
  }

  // A document with no heading styles at all: headings by their look. A short paragraph,
  // outside a table, a text box and a list, set far larger than the body is a chapter; one all in
  // bold and centered (or a little larger) is a section. Only when such paragraphs are
  // few, so a file that bolds every other line keeps its paragraphs.
  const body = (summaries['word/document.xml'] ?? []).filter((s) => !s.head);
  const bodySize = baseSize['word/document.xml'] ?? 24;
  if (!body.some((s) => s.level)) {
    const candidates = body.filter((s) => s.letters >= 2 && s.letters <= 80 && !s.inTable && !s.boxed && !s.list && !s.toc);
    const ratio = (s: Summary) => s.sizeSum / s.letters / bodySize;
    const big = candidates.filter((s) => ratio(s) >= 1.3);
    const strong = candidates.filter((s) => ratio(s) < 1.3 && s.bold >= s.letters * 0.95 && (s.para.jc === 'center' || ratio(s) >= 1.1));
    const paras = body.filter((s) => s.letters).length;
    if (big.length >= 2 && big.length <= Math.max(5, paras * 0.03)) for (const s of big) { s.level = 1; found.headingsByLook++; }
    if (strong.length >= 2 && strong.length <= paras * 0.06) for (const s of strong) { s.level = 2; found.headingsByLook++; }
  }

  // The space Word leaves above and below a paragraph, and the lines of its border, by its neighbours.
  const place = (list: Summary[], i: number) => {
    const before = (k: number) => { if (!list[k]?.inBox) do k--; while (list[k]?.inBox); else k--; return k; }, past = (k: number) => { if (!list[k]?.inBox) do k++; while (list[k]?.inBox); else k++; return k; };
    const p = list[i].para, prev = list[i].follows ? list[before(i)] : undefined, next = list[past(i)]?.follows ? list[past(i)] : undefined;
    const quiet = (a: Summary | undefined, b: Summary | undefined, of: Summary) => !!a && !!b && !!of.para.contextual && a.style === b.style;
    // The space a page of the web has around a paragraph (Autospacing) is not there at the head of the document, nor at the edges of a cell.
    const above = (k: number) => ((quiet(list[before(k)], list[k], list[k]) && list[k].follows) || (list[k].para.autoBefore && !list[k].follows && (k === 0 || list[k].inTable)) ? 0 : spaceBefore(list[k].para));
    const below = (k: number) => ((quiet(list[k], list[past(k)], list[k]) && list[past(k)].follows) || (list[k].para.autoAfter && list[k].inTable && !list[past(k)]?.follows) ? 0 : spaceAfter(list[k].para));
    const box = (q: Summary | undefined) => q && JSON.stringify([q.para.border, q.para.indStart ?? 0, q.para.indEnd ?? 0]);
    return {
      before: adds && prev ? 0 : above(i),
      after: below(i) + (adds && next ? above(past(i)) : 0),
      top: !p.border || box(prev) !== box(list[i]),
      bottom: !p.border || box(next) !== box(list[i]),
    };
  };

  // The lists an `ol` cannot number: every level of one is counted by counters of its own, as its numbers name each other.
  const counted = new Set<string>();
  for (const s of body) if (s.list && (s.level && !s.inTable || !numbering.plain(s.para.numId!, numbering.level(s.para.numId!, s.para.ilvl, s.style)))) counted.add(numbering.list(s.para.numId!) ?? '');

  const { sections, mirrored } = readSections((xmls[names[0]] ?? '').split('<!--box-->')[0], settings);
  // The grid most of its sections have; in a table there is none, unless the file asks for it.
  const grids = sections.map((s) => s.grid ?? 0), grid = grids.some(Boolean) ? grids.reduce((a, g) => (grids.filter((x) => x === g).length > grids.filter((x) => x === a).length ? g : a)) : undefined;
  // Word 2013 and on pays no heed to it: its cells stand on no grid (measured).
  const cellGrid = onOff(settings, 'adjustLineHeightInTable') === true && olderWord(settings);
  const han = HAN.test(xmls[names[0]] ?? '');
  const onGrid = (p: ParaProps, k?: number, inTable = false, east = false): ParaProps => (grid === undefined ? (han ? { ...p, han } : p) : { ...p, ...(han ? { han } : {}), ...(east ? { east } : {}), grid: inTable && !cellGrid ? 0 : k === undefined ? grid : grids[k] });

  // A rule for each style. One with no letters set in it is in Hebrew, as the document is.
  const charLooks = new Map<string, Partial<Look>>();
  script(`p:${styles.paraId(undefined)}`);
  const cased = /<w:(?:caps|smallCaps|w)[ /]/.test(stylesXml), typed = /<w14:(?:ligatures|num|stylistic)|<w:em /.test(stylesXml);
  for (const [key, n] of scripts) {
    const id = key.slice(2), complex = n.complex >= n.simple;
    if (key.startsWith('c:')) {
      const look = charLook(styles.resolved(id, false).run, complex, theme);
      charLooks.set(id, look);
      sheet.define(key, styles.name(id)!, styles.parent(id), charCss(look));
      continue;
    }
    const styled = styles.resolved(id || undefined).para, rtl = n.rtl >= n.ltr;
    const listed = !!styled.numId && styled.numId !== '0';
    const lvl = listed ? numbering.para(styled.numId!, numbering.level(styled.numId!, styled.ilvl, id)) : {};
    const p = onGrid(merge<ParaProps>({ indStart: lvl.indStart, indEnd: lvl.indEnd, indFirst: lvl.indFirst, tabList: lvl.tabList }, styled));
    const look = ofBlock(lookOf(styles.run(id || undefined, undefined, {}), complex, theme));
    const first = p.indFirst ?? 0;
    sheet.define(key, styles.name(id || undefined) ?? 'Normal', styles.parent(id), styleCss(p, look, {
      before: spaceBefore(p), after: spaceAfter(p), align: ALIGN[p.jc ?? 'start'] ?? 'start', start: p.indStart ?? 0, end: p.indEnd ?? 0,
      first: listed && !counted.has(numbering.list(styled.numId!) ?? '') && first < 0 ? 0 : first, top: true, bottom: true, rtl,
    }, cased, hyphens, typed));
  }

  const boxLooks = new Map<number, string>(), boxPlaces: Beside[] = [];
  const letters: number[] = sections.map(() => 0);

  // Pass 2: mark every paragraph with ⟦n⟧, carry run classes, drop hidden text.
  const ids = new Set<string>();
  const frames = new Map<number, (Beside & { drop?: boolean }) | null>();
  let lastFrame: { tag: string; id: number; n: number } | undefined;
  for (const [name, xml] of Object.entries(xmls)) {
    const list = summaries[name], twice = unread(xml);
    const boxesAt = xml.indexOf('<!--box-->'), headsAt = xml.indexOf(HEAD_MARK);
    const put = boxRanges(xml);
    let i = 0, section = 0, holder: number | undefined, carried: 'page' | 'column' | undefined, ended: { after: number; line: number } | undefined;
    /** The mark of the paragraph before was put in or taken out with changes recorded. */
    let recorded = false;
    const dropHidden = (inner: string, style: string | undefined) =>
      inner.replace(RUN, (run, body: string) => (!NOT_A_PLAIN_RUN.test(body) && drawnOf(body.match(RUN_PROPS)?.[0] ?? '', style).props.vanish === true ? '' : run));
    clean[name] = whole(xml.replace(PARA, (all, attrs = '', inner: string) => {
      const style = inner.match(/^\s*<w:pPr>[\s\S]*?<w:pStyle w:val="([^"]+)"/)?.[1];
      return `<w:p${attrs}>${dropHidden(inner, style)}</w:p>`;
    }));
    // Every numbered paragraph of the document is counted, in order, so a numbered
    // heading gets the number Word draws on it ("פרק ב", "2.3"): mammoth leaves it out.
    // Word's text boxes are counted after the text they stand in.
    const numbers = new Map<Summary, { number?: string; at?: ReturnType<Numbering['place']> }>();
    if (name === 'word/document.xml') {
      let sect = 0;
      const paras = [...xml.matchAll(PARA)].map((m, k) => ({ s: list[k], at: m.index, section: sectionEnds(m[2].match(/^\s*<w:pPr>[\s\S]*?<\/w:pPr>/)?.[0] ?? '') ? sect++ : sect })).filter((p) => p.s.list && !twice(p.at));
      for (const { s, section } of [...paras.filter((p) => !p.s.inBox), ...paras.filter((p) => p.s.inBox)]) {
        const ilvl = numbering.level(s.para.numId!, s.para.ilvl, s.style), number = numbering.next(s.para.numId!, ilvl, section);
        if (numbering.picture(s.para.numId!, ilvl)) found.pictureBullets++;
        numbers.set(s, { number, at: numbering.place(s.para.numId!, ilvl) });
      }
    }
    const marked = xml.replace(PARA, (_all, attrs = '', inner: string, offset: number) => {
      const around = place(list, i);
      const s = list[i++];
      const ppr = inner.match(/^\s*<w:pPr>[\s\S]*?<\/w:pPr>/)?.[0] ?? '';
      const own = bidiValue(ppr);
      const fromStyle = own === undefined ? s.para.bidi : undefined;
      const fromText = textDirection(inner);
      const ilvl = s.list ? numbering.level(s.para.numId!, s.para.ilvl, s.style) : 0;
      const listFmt = s.list ? numbering.format(s.para.numId!, ilvl) : undefined;
      const { number, at } = numbers.get(s) ?? {};
      if (number && s.level && !s.inTable) found.numberedHeadings++;
      if (s.level && !s.inTable && name === 'word/document.xml') {
        const styleName = styles.name(s.style);
        if (styleName && !/^heading [1-9]$/i.test(styleName)) found.headingStyles.add(styleName);
      }
      // The paragraph's look is what most of its letters have; bold and italic are its style's,
      // so what the writer made bold stays a <strong>. An empty one has its mark's look.
      const looks = new Map<string, { look: Look; n: number }>();
      const drawnSizes = new Map<number, number>(), drawnFonts = new Map<string, number>();
      // A line under a paragraph cannot be taken off a run in it, so it is the paragraph's only when all of it has one.
      let lined = true;
      const mark = merge(styles.run(s.style, undefined, {}), readRunProps(ppr.match(/<w:rPr>[\s\S]*?<\/w:rPr>/)?.[0] ?? ''));
      const rtlPara = s.rtl, ofStyle = lookOf(styles.run(s.style, undefined, {}), rtlPara, theme);
      for (const r of inner.slice(ppr.length).matchAll(RUN)) {
        if (NOT_A_PLAIN_RUN.test(r[1])) continue;
        const info = runInfo(r[1], s.style);
        if (info.hidden || !info.text) continue;
        lined &&= info.look.underline && info.look.under === ofStyle.under;
        const keyOf = ({ font, cover, size, color, spacing, kern, caps, stretch }: Look) => JSON.stringify([font, cover, size, color, spacing, kern, caps, stretch]);
        const drawn = info.plainLook(), key = keyOf(drawn);
        const e = looks.get(key) ?? looks.set(key, { look: drawn, n: 0 }).get(key)!;
        e.n += info.letters + info.text.length * 1e-4;
        const n = info.letters + info.text.length * 1e-4;
        drawnSizes.set(info.look.size, (drawnSizes.get(info.look.size) ?? 0) + n);
        drawnFonts.set(info.look.font, (drawnFonts.get(info.look.font) ?? 0) + n);
      }
      const most = [...looks.values()].sort((a, b) => b.n - a.n)[0]?.look ?? lookOf(mark, rtlPara, theme);
      // Its lines are as high as the text most of it is drawn in, a character style's included.
      const first = <T>(m: Map<T, number>) => [...m].sort((a, b) => b[1] - a[1])[0]?.[0], size = first(drawnSizes) ?? most.size, tall = first(drawnFonts) ?? most.font;
      const look: Look = { ...ofBlock(most), size, ...(tall !== most.font ? { tallAs: tall } : {}), bold: ofStyle.bold, italic: ofStyle.italic, underline: ofStyle.underline && lined, under: ofStyle.underline && lined ? ofStyle.under : undefined };
      // Word draws a number as its paragraph's mark is set, and as its level says over that.
      const drawn = at && lookOf(merge(mark, at.run), rtlPara, theme, scriptOfRun(at.bullet ? '' : (at.parts ?? []).map((p) => (typeof p === 'string' ? p : formatNumber(p.value, p.fmt))).join(''))), marked = drawn && runCss({ ...ofBlock(drawn), underline: look.underline, under: look.under, kern: look.kern, caps: look.caps, stretch: look.stretch }, { ...look, bold: false, italic: false });
      if (marked) {
        delete marked['--pagehtml-source-font'];
        // A bullet is the browser's own, in the size and color of Word's.
        if (at.bullet) delete marked['font-family'];
        else { if (drawn.bold !== look.bold) marked['font-weight'] = drawn.bold ? 'bold' : 'normal'; if (drawn.italic !== look.italic) marked['font-style'] = drawn.italic ? 'italic' : 'normal'; }
      }
      if (Object.values(s.para.border ?? {}).some((b) => b && !/^(nil|none)$/.test(b.style) && !cssBorder(b.style, 0).as)) found.fancyLines++;
      if (s.para.tabList?.some((t) => t.val === 'bar')) found.tabs++;
      const fact: Facts = {
        style: `p:${styles.paraId(s.style)}`,
        // Word's own setting wins when it says right to left; a paragraph Word leaves left
        // to right (often only by default) but writes in Hebrew is read by its text.
        bidi: rtlPara,
        dirSource: own === true ? 'paragraph' : fromStyle === true ? 'style' : fromText === true ? 'text' : 'ltr',
        para: s.para,
        look,
        place: {
          ...around, rtl: false,
          align: /^page/.test(s.para.jc ?? '') ? (s.para.jc === (s.rtl ? 'pageLeft' : 'pageRight') ? 'end' : 'start') : ALIGN[s.para.jc ?? 'start'] ?? 'start',
          start: s.para.indStart ?? 0, end: s.para.indEnd ?? 0, first: s.para.indFirst ?? 0,
        },
        empty: NOTHING.test(inner.replace(RULE, '')),
        end: review.endOf(ppr),
        breakBefore: undefined,
        onlyBreak: false,
        inTable: s.inTable,
        level: s.inTable ? null : s.level,
        listFmt,
        number: at && { ...at, numId: s.para.numId!, look: marked!, plain: !counted.has(at.list) },
        toc: s.toc,
      };
      // A paragraph Word leaves left to right keeps the side it names; one Word sets right to left has "left" at its start.
      if (own !== true && fromStyle !== true && /^(left|right)$/.test(s.para.jc ?? '') && fact.bidi) fact.place.align = s.para.jc!;
      fact.place.rtl = fact.bidi;
      const by = review.former(ppr);
      if (by) {
        const was = paraOf(by.props), same = was.style === s.style, bidi = bidiValue(by.props) ?? (own === true && !was.para.bidi ? textDirection(inner) === true : fact.bidi);
        const level = levelOf(was.style, was.own, was.para), jc = was.para.jc ?? 'start';
        fact.was = {
          by, style: `p:${styles.paraId(was.style)}`, para: was.para, bidi, level: level && level <= 6 && !s.toc && !s.head && !s.inTable ? level : null,
          look: same ? look : ofBlock(lookOf(styles.run(was.style, undefined, {}), bidi, theme)),
          place: {
            ...around, rtl: bidi, align: bidi && /^(left|right)$/.test(jc) && bidiValue(by.props) !== true && !was.para.bidi ? jc : ALIGN[jc] ?? 'start', start: was.para.indStart ?? 0, end: was.para.indEnd ?? 0, first: was.para.indFirst ?? 0,
            ...(spaceBefore(was.para) !== spaceBefore(s.para) ? { before: spaceBefore(was.para) } : {}), ...(spaceAfter(was.para) !== spaceAfter(s.para) ? { after: spaceAfter(was.para) } : {}),
          },
        };
      }
      const inBox = s.inBox && name === names[0];
      if (inBox) fact.section = headsAt >= 0 && offset > headsAt ? undefined : Math.max(0, Math.min(section, sections.length - 1));
      if (name === names[0] && !inBox && (boxesAt < 0 || offset < boxesAt) && (headsAt < 0 || offset < headsAt)) {
        const { column, after } = breaksOf(ppr);
        fact.section = Math.max(0, Math.min(section, sections.length - 1));
        letters[fact.section] = (letters[fact.section] ?? 0) + s.letters;
        // Outside columns a column break is a page break.
        const at = (kind: 'page' | 'column') => (kind === 'column' && (sections[fact.section!]?.cols ?? 1) < 2 ? 'page' : kind);
        const own = s.para.pageBreakBefore === true ? 'page' : column ? at('column') : undefined;
        fact.breakBefore = own === 'page' || carried === 'page' ? 'page' : own ?? carried;
        // At the head of a page the writer broke to, Word leaves of the space before a paragraph what the space after the one before it did not take.
        const last = facts[facts.length - 1], next = last?.section !== undefined && last.section !== fact.section && sections[fact.section]?.start !== 'continuous';
        // After a break that stands in the paragraph before it, it comes to the head of a page as any other does, and nothing of the space is left.
        if (last && s.follows && !adds && (next || fact.breakBefore === 'page') && fact.place.before) fact.place.before = carried === 'page' && own !== 'page' && !next ? 0 : Math.max(0, fact.place.before - (last.place.after ?? 0));
        carried = after && at(after);
        // One of a point's height after a table is there because Word wants a paragraph there (export.ts).
        const thin = s.para.lineRule === 'exact' && (s.para.line ?? 240) <= 20 && (/<\/w:tbl>\s*$/.test(xml.slice(Math.max(0, offset - 40), offset)) || /^\s*<w:tbl>/.test(xml.slice(offset + _all.length, offset + _all.length + 40)));
        // An empty paragraph that only ends a section stands at the end of the line before it, and takes none of its own. So too after a page break: it opens no page.
        // Not where the mark of either was put in or taken out with changes recorded: it is part of what is accepted or put back, and a paragraph whose mark is taken out runs into this one.
        const mark = review.endOf(ppr), joins = s.follows && !!last && !last.onlyBreak && last.section === fact.section && sectionEnds(ppr) && !mark && !recorded;
        recorded = !!mark;
        fact.onlyBreak = (!!after || thin || joins) && fact.empty && !s.list;
        // Its space after is taken from the space before the next paragraph, and what is left is added to the space after the line it stands on.
        if (ended && s.follows && !adds && !next && fact.breakBefore !== 'page') { const own = fact.place.before ?? 0, gap = ended.line + Math.max(0, own - ended.after); if (gap !== Math.max(own, ended.line)) fact.place.before = gap === ended.line ? 0 : gap; }
        ended = joins && fact.onlyBreak && !after && !thin ? { after: fact.place.after ?? 0, line: last.place.after ?? 0 } : undefined;
        // Nothing of it stays, so what it had before it goes on too.
        if (fact.onlyBreak && fact.breakBefore === 'page') carried = 'page';
        if (sectionEnds(ppr)) section++;
      }
      const east = grid !== undefined && [...inner.matchAll(/<w:t(?: [^>]*)?>([^<]*)/g)].reduce((n, m) => n + 2 * (m[1].match(/[\u3040-\u30ff\u3400-\u9fff\uf900-\ufaff]/g)?.length ?? 0) - (m[1].match(/\p{L}/gu)?.length ?? 0), 0) > 0;
      fact.para = onGrid(fact.para, fact.section, s.inTable, east);
      if (fact.was) fact.was.para = onGrid(fact.was.para, fact.section, s.inTable, east);
      const n = facts.length;
      const paraId = breaksOf(ppr).goesOn ? undefined : blockIdOf(/ w14:paraId="([^"]*)"/.exec(attrs)?.[1]);
      if (paraId !== undefined && !ids.has(paraId)) { ids.add(paraId); fact.blockId = paraId; }
      facts.push(fact);
      if (name === names[0] && (boxesAt < 0 || offset < boxesAt)) {
        const inHead = headsAt >= 0 && offset > headsAt, k = s.inBox ? boxAt(inner) : undefined;
        const area = areaOf(sections[fact.section ?? 0], s.inTable ? xml.slice(0, offset) : undefined, fact);
        if (k !== undefined) {
          // The paragraph that opens a box is set as the one the box is in.
          holder = k;
          const al = fact.place.align;
          const at = boxCss(onPage.boxes[k], area, /^(center|left|right)$/.test(al) ? al : (al === 'end') !== fact.bidi ? 'right' : 'left', { before: around.before / 20, after: around.after / 20 });
          boxLooks.set(k, at.css);
          boxPlaces.push({ ...at });
          fact.para = { ...fact.para, before: 0, after: 0 };
        } else if (inner.includes(BOX_CLOSE)) holder = undefined;
        else if (holder !== undefined && s.inBox) { const b = onPage.boxes[holder], w = parseFloat(b.css[0].slice(6)); for (const m of inner.matchAll(/\ue020(\d+)\ue021/g)) pictures[+m[1]].area = { width: w, left: 0, right: 0, page: w, indentLeft: area.indentLeft, indentRight: area.indentRight, cell: true }; }
        // A picture of a head: beside its text when it stands there, and else on the page.
        else if (inHead) for (const m of inner.matchAll(/\ue020(\d+)\ue021/g)) { const pic = pictures[+m[1]]; if (pic.anchor) { if (!/^(paragraph|line)$/.test(pic.anchor.v.from) || (pic.anchor.v.at ?? 0) < -3) pic.anchor.wrap = 'none'; pic.area = area; } }
      }
      if (name === names[0] && !inBox && (boxesAt < 0 || offset < boxesAt) && (headsAt < 0 || offset < headsAt)) {
        const area = areaOf(sections[fact.section ?? 0], s.inTable ? xml.slice(0, offset) : undefined, fact);
        for (const m of inner.matchAll(/\ue020(\d+)\ue021/g)) pictures[+m[1]].area = area;
        const frame = s.inTable || fact.breakBefore || s.head ? undefined : ppr.match(/<w:framePr [^>]*>/)?.[0];
        if (frame) {
          // Paragraphs of one frame follow each other and say the same.
          fact.frame = s.follows && lastFrame?.tag === frame && lastFrame.n === n - 1 ? lastFrame.id : n;
          if (fact.frame === n) frames.set(n, frameCss(frame, { ...area, indentLeft: 0, indentRight: 0 }, fact.bidi));
          lastFrame = { tag: frame, id: fact.frame, n };
          const box = frames.get(fact.frame);
          if (box && !box.drop) { found.frames--; if (fact.frame === n) found.framed++; }
          if (!box) { if (/ w:xAlign="center"/.test(frame) && fact.place.align !== 'justify') fact.place.align = 'center'; fact.frame = undefined; }
        }
      }
      // Nothing in it is seen: with its mark hidden too it is on no page, and else it is an empty line.
      const unseen = !fact.empty && NOTHING.test(dropHidden(inner, s.style).replace(RULE, '')), lastOfCell = /^\s*<\/w:tc>/.test(xml.slice(offset + _all.length));
      if (mark.vanish && (unseen || fact.empty) && !lastOfCell && !ppr.includes('<w:sectPr') && !fact.onlyBreak) { fact.hide = true; found.hidden++; }
      // Spaces alone too are a line in Word, and none in the text of a page: the line is written, and they are not seen.
      const spaces = !fact.empty && NOTHING.test(inner.replace(RULE, '').replace(/<w:t(?: [^>]*)?>[ \t\r\n]*<\/w:t>/g, ''));
      const blank = (unseen || spaces) && !fact.hide;
      const rest = markPageRefs(inner.slice(ppr.length), pageRefs, s.head ? (style, says) => { const of = `p:${styles.idOf(style) ?? ''}`; return /\\[nrsw]\b/i.test(says) ? sheet.chapter(of) : sheet.string(of); } : undefined).replace(RUN, (run, body: string) => {
        const chg = body.match(/<w:chg w:k="(\d+)"\/>/)?.[1];
        const fld = body.match(/<w:fld w:k="(\d+)"\/>/)?.[1];
        let was = '';
        // Every run in the same elements has their number.
        const within = (run: string, text: string, hidden = false) => {
          const key = `${chg ?? ''}|${fld ?? ''}|${was}|${text}|${hidden}`, [on, off] = hidden ? ['<span style="display: none">', '</span>'] : ['', ''];
          let k = runKeys.get(key);
          if (k === undefined) { k = runAttrs.length; runKeys.set(key, k); runAttrs.push({ open: `${chg ? review.open(+chg) : ''}${was ? `<span${was}>` : ''}${fld ? forms.open(+fld) : ''}${on}${text ? `<span${text}>` : ''}`, close: `${text ? '</span>' : ''}${off}${fld ? forms.close(+fld) : ''}${was ? '</span>' : ''}${chg ? review.close(+chg) : ''}` }); }
          return `<w:r><w:t>${OPEN}${k}${MID}</w:t></w:r>${run}<w:r><w:t>${CLOSE}</w:t></w:r>`;
        };
        const before = review.former(body.match(/^\s*<w:rPr>[\s\S]*?<\/w:rPr>/)?.[0] ?? '');
        if (NOT_A_PLAIN_RUN.test(body)) return (chg || fld) && !/<w:boxed|<w:p[ >]/.test(body) ? within(run, '') : run;
        const info = runInfo(body, s.style);
        const called = /<w:(?:foot|end)noteReference /.test(body);
        // Hidden text stays in the file. A note called from it is on no page, and has nothing to be called from.
        if (info.hidden) { found.hidden++; if (called) return ''; }
        if (!info.text && !called && !/<w:tab\/>/.test(body)) return run;
        found.fonts.set(info.look.font, info.look.held ? info.look.font : standIn(info.look.font, info.look.cover));
        if (NEAR_LINE.test(info.props.underline ?? '') || (info.look.frame && !cssBorder(info.props.frame!.style, 0).as)) found.fancyLines++;
        // What the run adds to its paragraph with its character style laid on it.
        const char = info.char, under: Look = { ...look, ...(char !== undefined ? charLooks.get(char) : {}), ...(s.joins ? saidOf(body, info.complex) : {}) };
        const cls = sheet.run(runCss(info.look, under), char === undefined ? undefined : `c:${char}`), hid = info.hidden && !fact.hide;
        if (before) {
          const old = runInfo(body.replace(/^\s*<w:rPr>[\s\S]*?<\/w:rPr>/, before.props), s.style), css = wasCss(info.look, old.look), named = old.char !== info.char;
          if (Object.keys(css).length || named) { was = wasAttr(before, write(css), named ? { class: sheet.named(old.char === undefined ? undefined : `c:${old.char}`) } : {}); found.looks++; }
        }
        // The document is in Hebrew; a run with letters of another language says so.
        const lang = info.letters && info.look.lang && !/^(he|iw|x-none)\b/i.test(info.look.lang) && !HEB.test(info.text) ? info.look.lang : undefined;
        // mammoth reads bold, italic, lines and raising from the run alone: the run says what Word draws, styles included.
        const { bold, italic, underline, strike, double, raised } = info.look;
        // A call is raised by mammoth itself.
        const plain = called ? run.replace(/<w:vertAlign [^>]*>/, '') : run.replace(body, `<w:rPr>${body.match(/<w:rStyle [^>]*>/)?.[0] ?? ''}${bold && !under.bold ? '<w:b/>' : ''}${italic && !under.italic ? '<w:i/>' : ''}${strike && !double ? '<w:strike/>' : ''}${underline && (double || (!under.underline && !info.look.under)) ? '<w:u w:val="single"/>' : ''}${raised ? `<w:vertAlign w:val="${raised}"/>` : ''}</w:rPr>${body.replace(/^\s*<w:rPr>[\s\S]*?<\/w:rPr>/, '')}`.replace(/\$/g, '$$$$'));
        if (!cls && !lang && !hid) return chg || fld || was ? within(plain, '') : plain;
        if (cls || lang) found.classedRuns++;
        return within(plain, `${cls ? ` class="${cls}"` : ''}${lang ? ` lang="${lang}"` : ''}`, hid);
      }) + (blank ? '<w:r><w:br/></w:r>' : '');
      return `<w:p${attrs}>${inList(ppr, s.list ? s.para.numId : undefined, ilvl)}<w:r><w:t>⟦${n}⟧</w:t></w:r>${rest}</w:p>`;
    });
    zip.set(name, whole(picturesNumbered(marked)).replace(/<w:(?:chg|fld|was|end) [^>]*>|<!--(?:head|tb|\/tb)-->/g, ''));
  }
  // The headers and footers, by the relation a section names them with.
  const rels = new Map([...(zip.text('word/_rels/document.xml.rels') ?? '').matchAll(/<Relationship [^>]*>/g)].map((m) => [m[0].match(/ Id="([^"]+)"/)?.[1], m[0].match(/ Target="\/?(?:word\/)?([^"]+)"/)?.[1]]));
  const heads = new Map<string, ReturnType<typeof readHead> | undefined>();
  const head = (id: string) => {
    if (!heads.has(id)) { const xml = zip.text(`word/${rels.get(id)}`); heads.set(id, xml === undefined ? undefined : readHead(xml, styles, theme, sheet, rich.get(id), adds)); }
    return heads.get(id);
  };
  const parts: Parts = {
    doc: asMammothReads(clean['word/document.xml'] ?? ''),
    // A note nothing calls is not on Word's pages either.
    notes: asMammothReads(['foot', 'end'].map((kind) => (clean[`word/${kind}notes.xml`] ?? '').replace(new RegExp(`<w:${kind}note [^>]*w:id="(-?\\d+)"[^>]*>[\\s\\S]*?</w:${kind}note>`, 'g'), (all, id: string) => (new RegExp(`<w:${kind}noteReference [^>]*w:id="${id}"`).test(clean['word/document.xml'] ?? '') ? all : ''))).join('')),
    shapes: ((original['word/document.xml'] ?? '').match(/<wps:wsp>[\s\S]*?<\/wps:wsp>/g) ?? []).filter((b) => !b.includes('<wps:txbx')).length,
    tracked: names.reduce((n, k) => n + ((original[k] ?? '').match(/<w:(?:ins|del|moveFrom|moveTo) |<w:(?:rPr|pPr|tblPr|trPr|tcPr|sectPr)Change /g) ?? []).length, 0),
    pages: names.reduce((n, k) => n + ((original[k] ?? '').match(/<w:(?:sectPrChange|cellMerge) /g) ?? []).length, 0),
  };
  const every = num(settings.match(/<w:defaultTabStop w:val="(\d+)"/)?.[1]);
  // Word makes no ligature that is not asked for.
  sheet.body['font-variant-ligatures'] = BODY_JOINS;
  if (han) Object.assign(sheet.body, HAN_BODY);
  // A word wider than its line goes on in the next.
  sheet.body['overflow-wrap'] = 'break-word';
  // Word breaks line after line. From 2013 on a space of a justified line gives up to a quarter of itself for one more word; an older file's gives nothing.
  sheet.body['--pagehtml-line-breaking'] = 'greedy';
  if (!olderWord(settings)) sheet.body['--pagehtml-word-space-min'] = '75%';
  sheet.theme = () => ({ ...named.colors, ...theme.fontCss() });
  if (hyphens) {
    sheet.body.hyphens = 'auto';
    const said = (tag: string) => num(settings.match(new RegExp(`<w:${tag} w:val="(\\d+)"`))?.[1]), most = said('consecutiveHyphenLimit'), zone = said('hyphenationZone') ?? 360;
    if (most) sheet.body['hyphenate-limit-lines'] = `${most}`;
    if (zone) sheet.body['hyphenate-limit-zone'] = pt(zone);
    if (onOff(settings, 'doNotHyphenateCaps')) sheet.body['--pagehtml-hyphenate-caps'] = 'none';
  }
  if (every !== undefined && every !== 720) sheet.body['tab-size'] = pt(every);
  found.fields = forms.list.length;
  found.works = works;
  found.wideFields = forms.wide;
  const headingStyle = (level: number) => `p:${styles.idOf(String(level)) ?? ''}`;
  return { carried, details: detailsOf(zip.text('docProps/core.xml')), headingStyle, maths, onPage, boxLooks, boxPlaces, numbering, marked: zip.bytes(), pictures, frames, sections, stylesXml: zip.text('word/styles.xml'), facts, parts, settings, found, pageRefs, sheet, normal: `p:${styles.paraId(undefined)}`, runAttrs, review, plan: planPages(sections, mirrored, onOff(settings, 'evenAndOddHeaders') === true, letters, head, { settings: settings + (original[names[0]] ?? '').match(/<w:footnotePr>[\s\S]*?<\/w:footnotePr>/g)?.join(''), notes: original[names[1]], noteRoom: (p) => { const h = readHead(p, styles, theme, new Sheet(), undefined, adds); return { lead: h.lead, all: h.height(0) }; }, paper: onOff(settings, 'displayBackgroundShape') === true ? paperOf(original[names[0]] ?? '') : undefined, chapter: ({ level, after }) => sheet.chapter(headingStyle(level), after) }) };
}

/**
 * A paragraph's properties with its place in a list written out, or with none. A style may put it
 * there, and mammoth looks for that only in the numbering: it numbers a style that a list names
 * though the style is in no list, and misses one that is in a list that does not name it.
 */
function inList(ppr: string, numId: string | undefined, ilvl: number): string {
  const bare = ppr.replace(/<w:numPr>[\s\S]*?<\/w:numPr>|<w:numPr\s*\/>/g, '');
  if (numId === undefined) return bare;
  const num = `<w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="${numId}"/></w:numPr>`;
  return bare ? bare.replace('<w:pPr>', `<w:pPr>${num}`) : `<w:pPr>${num}</w:pPr>`;
}

/** The column a paragraph is in, in points: its section's, or its cell's where the file gives it a width. */
function areaOf(s: Section | undefined, inCell: string | undefined, f: Facts): Area {
  const side = (rtl: boolean) => ({ indentLeft: (rtl ? f.place.end : f.place.start) / 20, indentRight: (rtl ? f.place.start : f.place.end) / 20 });
  if (inCell !== undefined) {
    const w = inCell.slice(inCell.lastIndexOf('<w:tc>')).match(/^<w:tc>\s*<w:tcPr>[\s\S]*?<w:tcW [^>]*>/)?.[0].match(/<w:tcW [^>]*>/)?.[0];
    const own = w && / w:type="dxa"/.test(w) ? +(w.match(/ w:w="(\d+)"/)?.[1] ?? 0) / 20 - 11.5 : 0;
    return { width: own > 0 ? own : Infinity, left: 0, right: 0, page: 0, cell: true, ...side(f.bidi) };
  }
  return { ...columnOf(s), ...side(f.bidi) };
}

/** A paragraph's frame as a box beside the text; null when nothing can stand beside it, and it stays in the text. */
function frameCss(tag: string, area: Area, rtl: boolean): (Beside & { drop?: boolean }) | null {
  const a = readFrame(tag), drop = / w:dropCap="(?:drop|margin)"/.test(tag), w = +(tag.match(/ w:w="(\d+)"/)?.[1] ?? 0) / 20;
  if (drop) return { css: `float:${rtl ? 'right' : 'left'}${a.left ? `;margin:0 ${rtl ? '0 0' : `${a.right}pt 0`} ${rtl ? `${a.left}pt` : '0'}` : ''}`, lines: false, moved: false, both: false, drop: true };
  // As wide as its text, in the middle: a paragraph is that already.
  if (!w && (a.h.align === 'center' || a.wrap === 'lines')) return null;
  const b = beside(a, w || 1, area);
  return b.lines && !w ? null : { ...b, css: `${b.css}${w ? `;width:${w}pt` : ''}` };
}

/** A horizontal line, which the format does not have: its paragraph is an empty one, with a line's height. */
const RULE = /<w:pict(?: [^>]*)?>\s*<v:rect [^>]*o:hr="t"(?:(?!<\/w:pict>)[\s\S])*<\/w:pict>/g;
const BIDI = /<w:bidi(?: w:val="([^"]*)")?\/>/;
function bidiValue(ppr: string): boolean | undefined {
  const m = ppr.match(BIDI);
  return m ? !['0', 'false', 'off'].includes(m[1]) : undefined;
}

// A PAGEREF field ("see page 12") shows the page Word laid the bookmark on. Its result
// is wrapped in marker runs naming the bookmark; the book puts its own page there.
const REF_OPEN = '\ue010';
const REF_MID = '\ue011';
const REF_CLOSE = '\ue012';
/** A page reference in a link is a link of its own, and HTML has none inside another: the one around it stops before it and goes on after. */
function linksApart(html: string): string {
  const open: { tag: string; name: string }[] = [];
  const back = (i: number) => open.slice(i).reverse().map((x) => `</${x.name}>`).join('');
  let from = -1;
  const out = html.replace(/<(\/?)([a-z][a-z0-9]*)(?: [^>]*?)?(\/?)>/g, (tag, end: string, name: string, one: string) => {
    if (one || /^(?:br|img|col)$/.test(name)) return tag;
    if (!end) {
      const outer = name === 'a' && / style="content: target-counter/.test(tag) ? open.findIndex((x) => x.name === 'a') : -1;
      if (outer >= 0) from = outer;
      const put = outer < 0 ? tag : `${back(outer)}${open.slice(outer + 1).map((x) => x.tag).join('')}${tag}`;
      open.push({ tag, name });
      return put;
    }
    open.pop();
    if (name !== 'a' || from < 0) return tag;
    const at = from;
    from = -1;
    return `${tag}${back(at + 1)}${open.slice(at).map((x) => x.tag).join('')}`;
  });
  return out === html ? html : out.replace(/<(strong|em|u|s|sup|sub|span)(?: class="[^"]*")?(?: lang="[^"]*")?><\/\1>/g, '').replace(/<a href="[^"]*"[^>]*><\/a>/g, '');
}

/** In place of a bookmark's name: the page of the field itself, and the number of pages. */
const COUNT = '\u0000count', HERE = '\u0000here', HERE_HEAD = '\u0000here-head', ALL = '\u0000all', STRING = '\u0000string';
/** `string`: in a running head, the named string of a style's text (STYLEREF). */
function markPageRefs(xml: string, refs: string[], string?: (style: string, says: string) => string | undefined): string {
  // The name of a field may be cut between runs.
  if (!xml.includes('<w:instrText')) return xml;
  const stack: { instr: string; mark: boolean; said?: boolean }[] = [];
  return xml.replace(RUN, (run: string, body: string) => {
    if (stack[0]?.mark && /<w:t(?: [^>]*)?>[^<]/.test(body)) stack[0].said = true;
    const kind = body.match(/<w:fldChar [^>]*w:fldCharType="(begin|separate|end)"/)?.[1];
    if (kind === 'begin') { stack.push({ instr: '', mark: false }); return run; }
    const top = stack[stack.length - 1];
    if (!top) return run;
    for (const t of body.matchAll(/<w:instrText(?: [^>]*)?>([^<]*)<\/w:instrText>/g)) top.instr += t[1].replace(/&quot;/g, '"');
    // One in a table of contents or in a link is of the text too.
    if (kind === 'separate' && stack.slice(0, -1).every((f) => !f.mark && /^\s*(?:TOC|HYPERLINK)\b/i.test(f.instr))) {
      const count = string ? null : /^\s*SEQ\s+("[^"]*"|[^\s\\]+)/i.exec(top.instr);
      if (count && !/\\h\b/i.test(top.instr)) { top.mark = true; refs.push(COUNT + top.instr); return `${run}<w:r><w:t>${REF_OPEN}${refs.length - 1}${REF_MID}</w:t></w:r>`; }
      const name = top.instr.match(/^\s*PAGEREF\s+(\S+)/)?.[1];
      const own = top.instr.match(string ? /^\s*(PAGE|NUMPAGES|SECTIONPAGES)\b/i : /^\s*(PAGE|NUMPAGES)\b/)?.[1].toUpperCase();
      const ref = string && top.instr.match(/^\s*STYLEREF\s+("[^"]*"|\S+)/i)?.[1], named = ref && string(ref.replace(/"/g, ''), top.instr);
      if (named) { top.mark = true; refs.push(`${STRING}${named}${/\\l\b/.test(top.instr) ? ', last' : ''}`); return `${run}<w:r><w:t>${REF_OPEN}${refs.length - 1}${REF_MID}</w:t></w:r>`; }
      if (own) { top.mark = true; refs.push(own === 'PAGE' ? (string ? HERE_HEAD : HERE) : ALL); return `${run}<w:r><w:t>${REF_OPEN}${refs.length - 1}${REF_MID}</w:t></w:r>`; }
      if (name) { top.mark = true; refs.push(name); return `${run}<w:r><w:t>${REF_OPEN}${refs.length - 1}${REF_MID}</w:t></w:r>`; }
    }
    if (kind === 'end') { stack.pop(); if (top.mark) return `<w:r><w:t>${string && !top.said ? '1' : ''}${REF_CLOSE}</w:t></w:r>${run}`; }
    return run;
  });
}

/** The color of the paper, where Word shows one. White is the paper itself. */
function paperOf(doc: string): string | undefined {
  const t = doc.match(/<w:background [^>]*>/)?.[0], c = cssColor(t?.match(/ w:color="(\w+)"/)?.[1]);
  return c && c !== '#ffffff' && c !== 'var(--pagehtml-theme-light-1)' ? c : undefined;
}

/** What only its own block should have: on an item with a list in it, CSS gives it to the inner list too. */
const OWN_BLOCK = /^(?:break-(?:inside|after)|background-color|border-|padding-)/;

/**
 * Private-use run markers → spans, one for neighbours of one look. mammoth writes a link, bold
 * and the like around each run apart, the markers' included, so a span may open in one element
 * and close in another: there it is cut in two, and each part stands inside its element.
 */
function runSpans(html: string, attrs: Around[]): string {
  let open = '';
  const joined = html.replace(new RegExp(`${CLOSE}${OPEN}(\\d+)${MID}|${OPEN}(\\d+)${MID}`, 'g'), (all, next: string | undefined, first: string | undefined) => {
    if (next !== undefined && next === open) return '';
    open = (next ?? first)!;
    return all;
  });
  // The span that is open, written where its first text is, and the inline elements opened in it.
  let span: string | null = null, waits = false;
  const inside: string[] = [];
  const spans = joined.replace(new RegExp(`${OPEN}(\\d+)${MID}|${CLOSE}|<(/?)([a-z][a-z0-9]*)[^>]*>|[^<${OPEN}${CLOSE}]+`, 'g'), (part, k: string | undefined, end: string | undefined, name: string | undefined) => {
    if (k !== undefined) { span = k; waits = true; inside.length = 0; return ''; }
    if (part === CLOSE) {
      const closed = waits, tags = inside.splice(0), shut = span === null ? '' : attrs[+span].close;
      span = null; waits = false;
      if (closed) return '';
      return `${tags.map((t) => `</${t.match(/^<(\w+)/)![1]}>`).reverse().join('')}${shut}${tags.map((t) => t.replace(/ id="[^"]*"/, '')).join('')}`;
    }
    if (span === null) return part;
    const back = () => { if (!waits) return ''; waits = false; return attrs[+span!].open; };
    if (name === undefined || /^(?:br|img)$/.test(name)) return back() + part;
    if (!end) { const b = back(); inside.push(part); return b + part; }
    if (inside.length) { inside.pop(); return part; }
    // The element around the span ends before it.
    if (waits) return part;
    waits = true;
    return `${attrs[+span].close}${part}`;
  });
  return spans
    // A link that would run something: the words alone.
    .replace(/<a href="([^"]*)"[^>]*>((?:(?!<\/a>)[\s\S])*)<\/a>/g, (all, to: string, words: string) => (runs(to) ? words : all))
    .replace(/<a href="[^"]*"><\/a>/g, '')
    // The window Word opens a link in: nothing on a page, and not in the format.
    .replace(/(<a href="[^"]*")((?: [\w-]+="[^"]*")*?) target="[^"]*"/g, '$1$2')
    .replace(/<\/(strong|em|u|s|sup|sub)><\1>/g, '');
}

/**
 * Names of bookmarks as a file may have them. Another program than Word may write a name with a space, which no `id` has, or
 * the same name twice: a link goes to the first, as in Word and in a browser, and the other marks nothing.
 */
function namesOfMarks(html: string): string {
  const all = new Set([...html.matchAll(/ id="([^"]*)"/g)].map((m) => m[1])), names = new Map<string, string>(), seen = new Set<string>();
  for (const id of all) if (/\s/.test(id)) { let to = id.trim().replace(/\s+/g, '_') || '_'; while (all.has(to)) to += '_'; all.add(to); names.set(id, to); }
  return html
    .replace(/<a id="([^"]*)"><\/a>/g, (_a, id: string) => { if (!id || seen.has(id)) return ''; seen.add(id); return `<a id="${names.get(id) ?? id}"></a>`; })
    .replace(/ href="#([^"]*)"/g, (a, id: string) => (names.has(id) ? ` href="#${names.get(id)}"` : a));
}

export async function convertDocx(docx: ArrayBuffer): Promise<Converted> {
  let prepared: Awaited<ReturnType<typeof markParagraphs>>;
  try {
    prepared = await markParagraphs(docx);
  } catch (e) {
    if (e instanceof Broken || e instanceof TooLarge) throw e;
    throw new FileError(say('import.not-docx', { doc: '\u200e.doc', docx: '\u200e.docx' }));
  }
  const { marked, facts, parts, settings, found: word } = prepared;
  const result = await mammoth.convertToHtml({ arrayBuffer: marked, buffer: marked }, { styleMap });

  // The block nearest the marker takes them: the paragraph of a cell or a note, not the cell.
  // <tag ...>(inline openers)⟦n⟧ → <tag dir=… class=…>(inline openers)
  const { sheet } = prepared;
  const seen = new Set<number>();
  // An item inside an item is placed from it, not from the page.
  const items: (Placed | null)[] = [];
  const numbers = new Numbers(prepared.numbering, facts, sheet);
  // The items with a list inside them, by their paragraph's number.
  const holds = new Set([...result.value.matchAll(/⟦(\d+)⟧(?:(?!<\/li>|⟦)[\s\S])*?<(?:ul|ol)>/g)].map((m) => +m[1]));
  let html = result.value.replace(/<\/li>|<(p|h[1-6]|li|td|th)((?: [^>]*)?)>((?:<(?!(?:p|h[1-6]|table|ol|ul|li|td|th|blockquote)[ >])[^/>][^>]*>)*)⟦(\d+)⟧|<li[ >]/g,
    (all: string, tag: string | undefined, attrs: string, openers: string, n: string) => {
      if (all === '</li>') { items.pop(); return all; }
      // An item with no paragraph of its own (a level Word skips) is placed as the one around it.
      if (!tag) { items.push(items[items.length - 1] ?? null); return all; }
      const k = +n;
      const f = facts[k];
      seen.add(+n);
      const within = items[items.length - 1] ?? undefined;
      const item = tag === 'li';
      // A hidden item counts in Word and is in no count of the page: the number of the next one says so (`Numbers`, `olNumbers`).
      const number = tag === 'td' || tag === 'th' ? undefined : f.hide ? numbers.uncounted(k, item) : numbers.of(k, item);
      // Word's number hangs in the item's negative first line, as one inside the line does; the format's own marker stands outside it.
      const place: Placed = { ...f.place, ...(item && !number?.inside ? { first: Math.max(0, f.place.first) } : {}), ...(number?.inside ? { inside: true } : {}) };
      const at = (p: Placed) => (within ? { ...p, start: p.start - within.start, end: p.end - within.end } : p);
      const css = { ...paraCss(f.para, f.look, at(place)), ...number?.css };
      if (tabStops(f.para.tabList).length) place.tabbed = true;
      const over: Record<string, string> = {};
      if (within?.tabbed && !place.tabbed) over['--pagehtml-tab-stops'] = 'none';
      if (within?.inside && !number?.inside) over['list-style-position'] = 'outside';
      // One whose rules must not reach the list inside it holds its text in a paragraph, which has them. The space
      // after it is one of them: on the item it would come after the whole list, and Word has it after the words.
      const apartFrom = item && holds.has(+n) && (f.hide || parseFloat(css['margin-bottom'] ?? '0') > 0 || Object.keys(css).some((k) => OWN_BLOCK.test(k)));
      const sign = apartFrom && (f.hide ? 'none' : css['list-style-type']);
      if (sign) delete css['list-style-type'];
      if (item) items.push(apartFrom ? within ?? null : place);
      if (f.breakBefore && !f.inTable) css['break-before'] = f.breakBefore;
      const cls = tag === 'td' || tag === 'th' ? undefined : [sheet.para(css, f.style, over), number?.cls].filter(Boolean).join(' ');
      let told = cls === undefined ? '' : f.end;
      if (f.was && cls !== undefined) {
        const w = f.was, before: Placed = { ...w.place, ...(item && !number?.inside ? { first: Math.max(0, w.place.first) } : {}), ...(number?.inside ? { inside: true } : {}) };
        const old = { ...paraCss(w.para, w.look, at(before)), ...number?.css };
        if (sign) delete old['list-style-type'];
        if (css['break-before']) old['break-before'] = css['break-before'];
        const was = [sheet.para(old, w.style, over), number?.cls].filter(Boolean).join(' '), name = (level: number | null) => (level ? `h${level}` : 'p'), drawn = tag === 'p' ? name(f.level) : tag;
        const rest = { ...(was !== cls ? { class: was } : {}), ...(w.bidi !== f.bidi ? { dir: w.bidi ? 'rtl' : 'ltr' } : {}), ...(/^(p|h\d)$/.test(tag) && !f.inTable && name(w.level) !== drawn ? { tag: name(w.level) } : {}) };
        if (Object.keys(rest).length) { told += wasAttr(w.by, '', rest); word.looks++; }
      }
      const extra: string[] = [];
      if (f.section !== undefined) extra.push(`data-s="${f.section}"${f.breakBefore && f.inTable ? ` data-b="${f.breakBefore}"` : ''}`);
      if (f.hide && !apartFrom) extra.push('style="display: none"');
      if (facts[+n].blockId) extra.push(`data-pagehtml-block="${facts[+n].blockId}"`);
      if (told && !apartFrom) extra.push(told.trim());
      if (f.onlyBreak) extra.push('data-gone="1"');
      if (f.frame !== undefined && (tag === 'p' || /^h/.test(tag))) extra.push(`data-frame="${f.frame}"`);
      if (f.bidi) extra.push('dir="rtl"');
      if (cls && !/ class="/.test(attrs)) extra.push(`class="${cls}"`);
      if (tag === 'p' && f.level) extra.push(`data-h="${f.level}"`);
      if (item && (f.number?.plain || !number?.cls) && listStyle(f.listFmt)) extra.push(`data-lf="${listStyle(f.listFmt)}"`);
      if (item && f.number?.plain && f.number.parts) extra.push(`data-n="${f.number.count}"`);
      if (apartFrom) return `<li${attrs}${extra.filter((x) => !/^(class|data-pagehtml-block)=/.test(x)).map((x) => ` ${x}`).join('')}${number?.inside || sign ? ` style="list-style-type:${sign || 'none'}"` : ''}><p class="${cls}"${f.hide ? ' style="display: none"' : ''}${facts[+n].blockId ? ` data-pagehtml-block="${facts[+n].blockId}"` : ''}${told} data-item="1">${openers}${f.empty ? '<br>' : ''}`;
      const own = cls ? attrs.replace(/ class="([^"]*)"/, ` class="$1 ${cls}"`) : attrs;
      return `<${tag}${own}${extra.length ? ' ' + extra.join(' ') : ''}>${openers}${f.empty && !f.onlyBreak ? '<br>' : ''}`;
    });
  html = html.replace(/<p[^>]* data-gone="1"[^>]*><\/p>/g, '').replace(/ data-gone="1"/g, '');
  // What was in it is not written here (a letter of a symbol font with no letter for it): the line is there all the same.
  html = html.replace(/(<(p|h[1-6])\b[^>]*>)<\/\2>/g, '$1<br></$2>');
  html = html.replace(/(<p class="[^"]*"(?: style="[^"]*")?(?: data-[\w-]+="[^"]*")*?) data-item="1">([\s\S]*?)(?=<(?:ul|ol)>)/g, '$1>$2</p>');
  // Markers mammoth placed where a paragraph made no block of its own (empty paragraphs,
  // a table cell's inner paragraph, an image paragraph merged away).
  const strayMarkers = (html.match(/⟦\d+⟧/g) ?? []).length;
  html = html.replace(/⟦\d+⟧/g, '');

  // Headings mammoth did not know by name (כותרת 1, an outline level, or by look).
  html = html.replace(/<p((?: [^>]*?)?) data-h="(\d)"([^>]*)>([\s\S]*?)<\/p>/g, (_all, a: string, h: string, b: string, inner: string) => {
    word.headingsByStyle++;
    return `<h${h}${a}${b}>${inner}</h${h}>`;
  });
  word.headingsByStyle = Math.max(0, word.headingsByStyle - word.headingsByLook);
  html = olNumbers(html);
  word.lettered = (html.match(/<ol [^>]*list-style-type:hebrew/g) ?? []).length;
  word.written = numbers.written;
  Object.assign(sheet.body, numbers.reset());
  // The numbers of headings a page says (`chapStyle`, STYLEREF \\s): by the first of them that has one.
  for (const c of sheet.chapters.values()) { const f = facts.find((x) => x.style === c.key && x.number?.parts); c.says = f && numbers.chapter(f.number!); }
  // Word draws the number of a paragraph with nothing in it: its line is there.
  html = html.replace(/(<(li|p|h[1-6])((?: [^>]*)?)>(?:<a id="[^"]*"><\/a>)*)(?=<\/\2>)/g, (all, _open, tag: string, attrs: string) => (tag === 'li' || / class="[^"]*\bn\d+\b/.test(attrs) ? `${all}<br>` : all));
  html = prepared.review.placed(runSpans(html, prepared.runAttrs));

  word.wordToc = facts.filter((f) => f.toc).length;
  // A page reference points at its bookmark (mammoth writes each as <a id="name">); the
  // book writes the page there after layout. Word's number stays until then, as a
  // placeholder of about the right width.
  const counts = new Map<string, number>(), chapters = [...new Map(prepared.sections.flatMap((s) => (s.chapter ? [[`${s.chapter.level}${s.chapter.after}`, s.chapter] as const] : []))).values()];
  const anchors = new Set([...html.matchAll(/<a id="([^"]+)">/g)].map((m) => m[1]));
  html = html.replace(new RegExp(`${REF_OPEN}(\\d+)${REF_MID}([^${REF_OPEN}${REF_CLOSE}]*)${REF_CLOSE}`, 'g'), (_all, k: string, shown: string) => {
    // The number stands inside the look and the changes it has. One a tracked change took out is text.
    const own = prepared.pageRefs[+k], parts = shown.split(/(<[^>]*>)/), live: number[] = [];
    let gone = 0;
    parts.forEach((p, i) => { if (/^<del[ >]/.test(p)) gone++; else if (p === '</del>') gone--; else if (p && !gone && p[0] !== '<') live.push(i); });
    const t = live.map((i) => parts[i]).join('').trim();
    const put = (tag: string, attrs: string, content: string, before = '') => { live.forEach((i, n) => { parts[i] = n ? '' : `<${tag}${attrs} style="${before}content: ${content}">${t}</${tag}>`; }); return parts.join(''); };
    // The number of the chapter before it: where the page it leads to has one, Word shows it.
    const chapter = own.startsWith(COUNT) ? undefined : chapters.map(({ level, after }) => { const at = t.lastIndexOf(after), of = sheet.chapters.get(`${prepared.headingStyle(level)}|${after}`); return at > 0 && of?.says ? { of, page: t.slice(at + after.length) } : undefined; }).find((x) => x?.page);
    // Its form is what Word shows: the field may say nothing of it, and the section does.
    const alone = chapter?.page ?? t, style = /^[\u05d0-\u05ea]+[ \u00a0]ע״[אב]$/.test(alone) ? ', pagehtml-daf' : /^[\u05d0-\u05ea]/.test(alone) ? ', hebrew' : /^[ivxlcdm]+$/.test(alone) ? ', lower-roman' : /^[IVXLCDM]+$/.test(alone) ? ', upper-roman' : '';
    if (own.startsWith(COUNT)) {
      const m = /^\s*SEQ\s+(?:"([^"]*)"|([^\s\\]+))(.*)$/is.exec(own.slice(COUNT.length))!, counter = counterName(m[1] ?? m[2]), says = m[3], number = +t, last = counts.get(counter) ?? 0;
      if (!/\d|^[ivxlcdm]+$|^[a-z]{1,2}$|^[\u05d0-\u05ea]/i.test(t)) return shown;
      const form = /\\\*\s*(ROMAN|roman|ALPHABETIC|alphabetic|HEBREW1|hebrew1)/.exec(says)?.[1], css = form ? `, ${{ R: 'upper-roman', r: 'lower-roman', A: 'upper-alpha', a: 'lower-alpha', H: 'hebrew', h: 'hebrew' }[form[0]]}` : '';
      const same = /\\c\b/i.test(says), from = /\\r\s*(\d+)/i.exec(says)?.[1];
      // One that starts again (at a chapter) starts here from what Word shows.
      const set = same ? undefined : from !== undefined ? +from : /\\s\b/i.test(says) && number !== last + 1 && number > 0 ? number : undefined;
      counts.set(counter, set ?? last + (same ? 0 : 1));
      word.counts++;
      return put('span', '', `counter(${counter}${css})`, same ? '' : set !== undefined ? `counter-set: ${counter} ${set}; ` : `counter-increment: ${counter}; `);
    }
    if (own === HERE_HEAD && chapter) { live.forEach((i, n) => { parts[i] = n ? '' : `<span style="content: string(${chapter.of.name})">${t.slice(0, t.length - chapter.page.length)}</span><span style="content: counter(page${style})">${chapter.page}</span>`; }); return parts.join(''); }
    if (own === HERE || own === HERE_HEAD || own === ALL) return t ? put('span', '', `counter(${own !== ALL ? 'page' : 'pages'}${style})`) : shown;
    if (own.startsWith(STRING)) return t ? put('span', '', `string(${own.slice(STRING.length)})`) : shown;
    const name = escapeHtml(own);
    if (!anchors.has(name)) return shown;
    word.pageRefs++;
    const before = chapter ? `${chapter.of.says!.replace(/counter\(/g, 'target-counter(attr(href url), ').replace(/"/g, '&quot;')} &quot;${chapter.of.after}&quot; ` : '';
    return t ? put('a', ` href="#${name}"`, `${before}target-counter(attr(href url), page${style})`) : shown;
  });
  html = html.replace(new RegExp(`[${REF_OPEN}${REF_MID}${REF_CLOSE}]`, 'g'), '');
  html = rubies(boxes(linksApart(html)));

  // Footnote numbers as Word shows them: its format, and where it starts again.
  const numbering = { footnote: noteNumbering(parts.doc, settings, 'footnote'), endnote: noteNumbering(parts.doc, settings, 'endnote') };
  const refs = { footnote: 0, endnote: 0 };
  for (const m of html.matchAll(/<a href="#(foot|end)note-\d+" id="(?:foot|end)note-ref-\d+">/g)) refs[`${m[1]}note` as 'footnote' | 'endnote']++;
  const labelled = (k: 'footnote' | 'endnote') => refs[k] > 0 && refs[k] === numbering[k].labels.length;
  const next = { footnote: 0, endnote: 0 };
  html = html.replace(/<a href="#(foot|end)note-(\d+)" id="((?:foot|end)note-ref-\d+)">/g, (all, kind: string, n: string, id: string) => {
    const k = `${kind}note` as 'footnote' | 'endnote';
    if (!labelled(k)) return all;
    return `<a href="#${kind}note-${n}" id="${id}" data-label="${escapeHtml(numbering[k].labels[next[k]]).replace(/"/g, '&quot;')}"${numbering[k].own[next[k]++] ? ' data-own="1"' : ''}>`;
  });

  const looks = new WordTableStyles(prepared.stylesXml, (n) => sheet.free(n));
  sheet.tables = () => looks.css();
  const tables = restoreTables(html, parts.doc, prepared.stylesXml, prepared.sections, looks, olderWord(settings));
  const images = restoreImages(drawingsAsText(tables.html), prepared.pictures, parts.doc + parts.notes);
  // A table with no rows.
  html = images.html.replace(/<table[^>]*>(?:<colgroup>(?:<col[^>]*>)*<\/colgroup>)?<\/table>/g, '');
  const found = inspect(parts, html);
  html = notesInPlace(html).html;
  const { plan } = prepared, pageNotices = plan.notices, running = cutHeads(html, plan.css);
  html = running.html;
  const wrapped = wrapSections(html, plan, sheet);
  // Paragraphs of a frame are one box beside the text.
  html = (running.heads + wrapped.html).replace(/<(p|h[1-6])(?: [^>]*)? data-frame="(\d+)"[^>]*>[\s\S]*?<\/\1>(?:\s*<(p|h[1-6])(?: [^>]*)? data-frame="\2"[^>]*>[\s\S]*?<\/\3>)*/g, (all, _tag, k: string) => `<div style="${prepared.frames.get(+k)!.css}">${all.replace(/ data-frame="\d+"/g, '')}</div>`);
  html = mathsIn(html, prepared.maths);
  html = boxesInPlace(html, (k) => prepared.boxLooks.get(k)!);
  const comments = prepared.review.html(html);
  if (comments) html += `\n${comments}`;
  const { kept, lost } = prepared.review, reviewed: Notice[] = [];
  if (kept) reviewed.push({ level: 'ok', text: say('import.comments', { count: kept }) });
  if (lost) reviewed.push({ level: 'lost', text: say('import.comments-lost', { count: lost }) });
  html = html.replace(/>[^<]*\t[^<]*/g, (text) => { sheet.tabs = true; return text.replace(/\t+/g, (t) => `<span class="tab">${'&#9;'.repeat(t.length)}</span>`); });
  // A heading with no number: Word writes the page's number alone.
  for (const c of sheet.chapters.values()) if (!c.says) { plan.css = plan.css.replaceAll(`string(${c.name}) `, ''); running.css = running.css.replaceAll(`string(${c.name}) `, ''); }
  const wordNotices = wordReport(word, numbering.footnote, refs.footnote, labelled('footnote'));

  html = namesOfMarks(html);
  const { details } = prepared;
  return {
    html,
    ...(onOff(settings, 'trackRevisions') === true ? { track: true as const } : {}),
    ...(Object.keys(details).length ? { details } : {}),
    fonts: prepared.carried.map((f) => ({ ...f, family: bare(f.family) })),
    css: sheet.css(prepared.normal, [plan.css, running.css].filter(Boolean).join('\n') || undefined),
    report: {
      paragraphs: facts.length,
      restoredOnBlocks: seen.size,
      strayMarkers,
      rtlParagraphs: facts.filter((f) => f.bidi).length,
      directionFrom: facts.reduce<Record<string, number>>((a, f) => ({ ...a, [f.dirSource]: (a[f.dirSource] || 0) + 1 }), {}),
      pageBreaks: facts.filter((f) => f.breakBefore === 'page').length,
      notices: [...found.notices, ...word.silent, ...reviewed, ...pageNotices, ...wordNotices, ...tables.notices, ...images.notices, ...besideNotices([...[...prepared.frames.values()].filter((x): x is Beside => !!x), ...prepared.boxPlaces]), ...drawnNotices(prepared.onPage), ...[...prepared.maths.lost].map(([text, n]): Notice => ({ level: 'changed', text: n > 1 ? `${text} (${n})` : text }))],
      coverage: found.coverage,
      warnings: result.messages.map((m: { type: string; message: string }) => `${m.type}: ${m.message}`),
    },
  };
}

/** A file that keeps to the layout of Word before 2013. */
const olderWord = (settings: string) => !(+(settings.match(/<w:compatSetting [^>]*w:name="compatibilityMode"[^>]*>/)?.[0].match(/ w:val="(\d+)"/)?.[1] ?? 0) >= 15);

/** What Word draws, and what of it is not as in Word. */
function drawnNotices(p: OnPage): Notice[] {
  const out: Notice[] = [], boxes = p.boxes.length;
  if (boxes) out.push({ level: 'ok', text: say('import.text-boxes', { count: boxes }) });
  if (p.shapes) out.push({ level: 'ok', text: say('import.shapes', { count: p.shapes }) });
  if (p.unknown) out.push({ level: 'changed', text: say('import.shapes-unknown', { count: p.unknown }) });
  if (p.runs) out.push({ level: 'ok', text: say('import.linked-boxes', { runs: p.runs }) });
  if (p.apart) out.push({ level: 'changed', text: say('import.linked-boxes-apart', { count: p.apart }) });
  if (p.arts) out.push({ level: 'changed', text: say('import.word-art', { count: p.arts }) });
  if (p.charts) out.push({ level: 'changed', text: say('import.charts', { count: p.charts }) });
  if (p.diagrams) out.push({ level: 'changed', text: say('import.diagrams', { count: p.diagrams }) });
  if (p.stood) out.push({ level: 'changed', text: say('import.drawings-as-picture', { count: p.stood }) });
  const GONE: Record<OnPage['missing'][number], (n: number) => string> = {
    chart: (n) => (p.lone ? say('import.lost-charts', { count: n }) : say('import.lost-charts-in-group', { count: n })),
    diagram: (n) => (p.lone ? say('import.lost-diagrams', { count: n }) : say('import.lost-diagrams-in-group', { count: n })),
    ink: (n) => (p.lone ? say('import.lost-ink', { count: n }) : say('import.lost-ink-in-group', { count: n })),
    other: (n) => (p.lone ? say('import.lost-parts', { count: n }) : say('import.lost-parts-in-group', { count: n })),
  };
  for (const k of ['chart', 'diagram', 'ink', 'other'] as const) { const n = p.missing.filter((m) => m === k).length; if (n) out.push({ level: 'lost', text: GONE[k](n) }); }
  for (const what of new Set(p.lost)) out.push({ level: 'changed', text: `${what}.` });
  if (p.inCells) out.push({ level: 'changed', text: say('import.boxes-in-cells', { count: p.inCells }) });
  return out;
}

const escapeHtml = (t: string) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

/** What the author wrote of the file itself. */
function detailsOf(core = ''): FileDetails {
  const out: FileDetails = {};
  for (const [k, ns] of [['title', 'dc'], ['subject', 'dc'], ['keywords', 'cp'], ['description', 'dc'], ['category', 'cp']] as const) {
    const said = core.match(new RegExp(`<${ns}:${k}(?:\\s[^>]*)?>([^<]*)</${ns}:${k}>`))?.[1];
    // Word writes the end of a line as `_x000d_` and a line feed.
    const t = said?.replace(/&(?:#x([\da-f]+)|#(\d+)|(quot|apos|lt|gt|amp));/gi, (_, hex?: string, dec?: string, name?: string) => (name ? { quot: '"', apos: "'", lt: '<', gt: '>', amp: '&' }[name.toLowerCase()]! : String.fromCodePoint(Math.min(hex ? parseInt(hex, 16) : Number(dec), 0x10ffff)))).replace(/_x000d_/gi, '').replace(/\r\n?/g, '\n').trim();
    if (t) out[k] = t;
  }
  return out;
}

/** Letters of runs marked `noProof` by hand: inside a field (a number of a page, a table of contents) Word marks its own result, which says nothing of the author. */
function unproofedIn(xml: string): number {
  let depth = 0, n = 0;
  if (!xml.includes('<w:noProof')) return 0;
  for (const m of xml.matchAll(/<w:fldChar [^>]*w:fldCharType="(begin|end)"|<w:(fldSimple)\b[^>]*[^/]>|<\/w:(fldSimple)>|<w:r(?: [^>]*)?>\s*<w:rPr>((?:(?!<\/w:rPr>)[\s\S])*)<\/w:rPr>((?:(?!<\/w:r>)[\s\S])*)<\/w:r>/g)) {
    if (m[1] === 'begin' || m[2]) depth++;
    else if (m[1] === 'end' || m[3]) depth--;
    else {
      // A run holds its field's sign as well as its text.
      if (!depth && /<w:noProof(?: w:val="(?:1|true|on)")?\/>/.test(m[4])) n += (m[5].match(/<w:t(?: [^>]*)?>[^<]*/g) ?? []).join('').replace(/<[^>]*>/g, '').replace(/\s/g, '').length;
      for (const f of m[5].matchAll(/w:fldCharType="(begin|end)"/g)) depth += f[1] === 'begin' ? 1 : -1;
    }
  }
  return n;
}

/** What was carried over from Word that mammoth alone drops, as report lines. */
function wordReport(w: WordFindings, notes: ReturnType<typeof noteNumbering>, refs: number, labelled: boolean): Notice[] {
  const out: Notice[] = [];
  if (w.headingsByStyle) out.push({ level: 'ok', text: say('import.headings-by-style', { count: w.headingsByStyle, styles: w.headingStyles.size ? ` (${[...w.headingStyles].slice(0, 3).join(', ')})` : '' }) });
  if (w.headingsByLook) out.push({ level: 'changed', text: say('import.headings-by-look', { count: w.headingsByLook }) });
  if (refs && labelled && (notes.fmt !== 'decimal' || notes.restart !== 'continuous')) {
    const how = [notes.fmt === 'hebrew1' || notes.fmt === 'hebrew2' ? say('import.notes-in-letters') : notes.fmt !== 'decimal' ? say('import.notes-in-word-format') : '', notes.restart === 'eachSect' ? say('import.notes-by-section') : notes.restart === 'eachPage' ? say('import.notes-by-page') : ''].filter(Boolean).join(', ');
    out.push({ level: 'ok', text: say('import.notes-numbered', { how }) });
  }
  if (refs && !labelled) out.push({ level: 'changed', text: say('import.notes-not-numbered') });
  const swapped = [...w.fonts].filter(([a, b]) => a !== b).map(([a, b]): [string, string] => [bare(a), b.replace(/ as .*/, '')]);
  if (w.fonts.size) out.push({ level: 'ok', text: say('import.look') });
  if (swapped.length) out.push({ level: 'changed', text: say('import.fonts-replaced', { fonts: swapped.slice(0, 6).map(([a, b]) => `${a} ← ${b}`).join(', '), more: swapped.length > 6 ? '…' : '' }), swapped });
  if (w.tabs) out.push({ level: 'changed', text: say('import.bar-tabs', { count: w.tabs }) });
  if (w.fancyLines) out.push({ level: 'changed', text: say('import.fancy-lines', { count: w.fancyLines }) });
  if (w.dropCaps) out.push({ level: 'ok', text: say('import.drop-caps', { count: w.dropCaps }) });
  if (w.framed) out.push({ level: 'ok', text: say('import.framed-paragraphs', { count: w.framed }) });
  if (w.frames) out.push({ level: 'changed', text: say('import.floating-paragraphs', { count: w.frames }) });
  if (w.vertical) out.push({ level: 'changed', text: say('import.vertical-cells', { count: w.vertical }) });
  if (w.behind) out.push({ level: 'changed', text: say('import.page-background') });
  if (w.pictureBullets) out.push({ level: 'changed', text: say('import.picture-bullets', { count: w.pictureBullets }) });
  if (w.effects) out.push({ level: 'changed', text: say('import.letter-effects', { count: w.effects }) });
  if (w.unproofed) out.push({ level: 'changed', text: say('import.unproofed', { count: w.unproofed }) });
  if (w.written) out.push({ level: 'changed', text: say('import.written-numbers', { count: w.written }) });
  if (w.fields) out.push({ level: 'ok', text: say('import.form-fields', { count: w.fields }) });
  if (w.works) {
    const { count: n, lost } = w.works;
    if (n.index) out.push({ level: 'ok', text: say('import.index-marks', { count: n.index }) });
    if (n.cite) out.push({ level: 'ok', text: say('import.citations', { count: n.cite }) });
    if (n.formula) out.push({ level: 'ok', text: say('import.formulas', { count: n.formula }) });
    if (n.merge) out.push({ level: 'ok', text: say('import.merge-fields', { count: n.merge }) });
    if (lost.place) out.push({ level: 'lost', text: say('import.index-marks-lost', { count: lost.place }) });
    if (lost.range) out.push({ level: 'changed', text: say('import.index-ranges', { count: lost.range }) });
    if (lost.line) out.push({ level: 'changed', text: say('import.index-lines', { count: lost.line }) });
    if (lost.source) out.push({ level: 'changed', text: say('import.citations-as-text', { count: lost.source }) });
  }
  if (w.wideFields) out.push({ level: 'changed', text: say('import.wide-fields', { count: w.wideFields }) });
  if (w.checkboxes) out.push({ level: 'ok', text: say('import.checkboxes', { count: w.checkboxes }) });
  if (w.numberedHeadings) out.push({ level: 'ok', text: say('import.numbered-headings', { count: w.numberedHeadings }) });
  if (w.wordToc) out.push({ level: 'ok', text: say('import.contents') });
  if (w.pageRefs) out.push({ level: 'ok', text: say('import.page-references', { count: w.pageRefs }) });
  if (w.counts) out.push({ level: 'ok', text: say('import.caption-numbers', { count: w.counts }) });
  if (w.lettered) out.push({ level: 'ok', text: say('import.hebrew-lists', { count: w.lettered }) });
  if (w.hidden) out.push({ level: 'ok', text: say('import.hidden', { count: w.hidden }) });
  return out;
}
