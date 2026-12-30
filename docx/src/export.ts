import { type FileDetails } from '../../document/src/details';
import { headingLevel, isNormal } from '../../document/src/content';
import { isEndnote } from '../../document/src/roles';
import { say } from '../../document/src/words';
import { WORD_ARTS } from './word';
// A document in the format → a Word file. Styles
// go as Word's styles, so that whoever gets the file can go on working in it; the pages do not
// go, since Word lays out by itself. Every measure is what the importer reads back.
import { fieldOf, sourcesXml } from './works';
import { dafField } from './daf';
import { lastName, type LastLines } from './last';
import { onPageXml, shapesXml } from './drawn';
import { Counted, levelXml, Lists, markerLook, partsOf } from './counted';
import { boxesIn, checkboxOf, dateOf } from '../../document/src/fields';
import { indexOrder, indexAt } from '../../document/src/indexes';
import { readingsIn } from '../../document/src/ruby';
import { bibliographyAt, citeStyleOf, sourcesOf } from '../../document/src/cite';
import { columnsAt, columnRoom } from '../../document/src/sections';
import { isTextMark, marksIn, textMarksOf, type MarkPlace, type TextMark } from '../../document/src/marks';
import { formOf, type FormField } from '../../document/src/forms';
import { singleLine } from '../../document/src/like';
import { formerElement, wasOf, markOf } from '../../document/src/was';
import { formerStyle, lookChangeOf, authorOf, changeOf, changesOf, commentPlaces, commentsAt, commentsOf, isReview, type ChangeKind, trackOf } from '../../document/src/review';
import { lookAs, paragraphStyles, blockLook, docStyles, listOf, raised, styleOf, withParagraphStyle } from '../../document/src/format';
import { contentsAt } from '../../document/src/contents';
import { formerTables, tablesOf, elementOf } from '../../document/src/serialize';
import { partOf, partsOf as tableParts } from '../../document/src/tableparts';
import { tableChanges, tableStyleOf } from '../../document/src/table';
import { Doc, shareOf, KEEP, POINT, isMark, sameLook, type Block, type CellPos, type InlineStyle, type MultiCol, type Run, type TablePos, type Wrap } from '../../document/src/model';
import { hiddenText } from '../../document/src/hidden';
import { formatCounter, MARGIN_BOXES, type ContentPart, type CounterStyle, type MarginBox, type PageKind, noteLine, pageKind, pageSize } from '../../document/src/page';
import { imageBox, turnedBy, type ImageBox, spreadOf } from '../../document/src/image';
import { inTextStyle, stringsOfStyle, type DocStyle } from '../../document/src/styles';
import { linesOfText, type SaidLine, type SaidRun } from '../../document/src/said';
import { readHtml } from '../../document/src/parse';
import { type Computed, PX_PER_PT } from '../../document/src/style';
import { type HtmlNode, type PageSetup } from '../../document/src/html';
import { gapNote, type GapId } from '../../document/src/beyond';
import { linesOf, shadowsOf } from '../../document/src/letters';
import { openingOf } from '../../document/src/openings';
import { inksOf } from '../../document/src/inks';
import { readSvg } from '../../document/src/svg';
import { rowBlockIds } from '../../document/src/blockid';
import { stylesheetOf } from '../../document/src/reform';
import { tableStyleLook } from '../../document/src/tablestyles';
import { themed, themeOf } from '../../document/src/theme';
import { plainHex, themeXml, withTheme } from './theme';
import { byDirection, colorOf, esc, fontNames, indent, INSTEAD, laid, line, OF_CSS, over, paraProps, pPr, plainFont, rPr, runProps, tw, type Props } from './look';
import { controlOf } from './forms';
import { fillOf } from './effects';
import { ommlOf } from './omml';
import { tableLookXml, tableStylesXml } from './tablelook';
import { Zip } from './zip';

export interface Exported {
  bytes: Uint8Array;
  /** What did not go in, or went in another way, with counts. */
  report: Map<string, number>;
}

const NS = 'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" mc:Ignorable="w14 w15" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"';
/** The lasting id of a paragraph or a row, as Word has its own. */
const paraId = (id: string | undefined) => (id ? ` w14:paraId="${id.toUpperCase()}" w14:textId="77777777"` : '');
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', PKG = 'http://schemas.openxmlformats.org/package/2006';

/** The number formats the format and Word both have. */
const FMT: Record<CounterStyle, string> = { decimal: 'decimal', hebrew: 'hebrew1', 'lower-roman': 'lowerRoman', 'upper-roman': 'upperRoman', 'lower-alpha': 'lowerLetter', 'upper-alpha': 'upperLetter', 'pagehtml-daf': 'decimal' };
/** Word's names of what stands between a chapter's number and the page's (`chapSep`). */
const CHAPTER: Record<string, string> = { '-': 'hyphen', '.': 'period', ':': 'colon', '\u2014': 'emDash', '\u2013': 'enDash' };
const SWITCH: Record<CounterStyle, string> = { decimal: 'Arabic', hebrew: 'HEBREW1', 'lower-roman': 'roman', 'upper-roman': 'ROMAN', 'lower-alpha': 'alphabetic', 'upper-alpha': 'ALPHABETIC', 'pagehtml-daf': 'Arabic' };
/**
 * The styles Word itself has. One of its names on a style that says it is another's own is taken for a clash: Word
 * renames it when it saves ("Title" is "Title1"), and it is no title any more.
 */
const OF_WORD = /^(title|subtitle|caption|header|footer|(foot|end)note text|annotation (text|subject)|balloon text|bibliography|block text|body text( [23]| first indent( 2)?| indent( [23])?)?|closing|date|document map|e-mail signature|envelope (address|return)|html (address|preformatted|(top|bottom) of form)|index [1-9]|index heading|(intense )?quote|list( [2-5])?|list (bullet|continue|number)( [2-5])?|list paragraph|macro|message header|no spacing|normal \(web\)|normal indent|note heading|plain text|revision|salutation|signature|table of (authorities|figures)|toa heading|toc [1-9]|toc heading)$/i;
const OF_WORD_TEXT = /^(annotation reference|book title|default paragraph font|(intense |subtle )?emphasis|(intense|subtle) reference|(foot|end)note reference|(followed)?hyperlink|hashtag|html (acronym|cite|code|definition|keyboard|sample|typewriter|variable)|line number|mention|page number|placeholder text|smart (hyperlink|link)|strong|unresolved mention)$/i;
const EAST: Record<string, string> = { 'Yusei Magic': 'ja-JP', 'Gowun Batang': 'ko-KR', 'ZCOOL XiaoWei': 'zh-CN' };
/** A paragraph no one sees: Word wants one after a table, and between two. */
const thin = (more = '') => `<w:p><w:pPr>${more}<w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/><w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr></w:pPr></w:p>`;

/** `lead`: the text boxes that go with it, which its paragraph holds in Word. */
type Item = ({ block: Block } | { table: TablePos; blocks: Block[] }) & { lead?: { table: TablePos; blocks: Block[] }[] };
const hrefOf = (w: readonly Wrap[] | undefined) => { const a = w?.find((x) => x.tag === 'a'); return a?.attrs.find((x) => x.name === 'href')?.value; };
const isCall = (w: readonly Wrap[] | undefined) => !!w?.some((x) => x.tag === 'a' && x.attrs.some((a) => a.name === 'role' && a.value === 'doc-noteref'));
const classesOf = (w: Wrap) => (w.attrs.find((a) => a.name === 'class')?.value ?? '').split(/\s+/).filter(Boolean);
const parentOf = (n: HtmlNode | null | undefined) => (n as { parentNode?: HtmlNode | null } | undefined)?.parentNode ?? null;
const attrOf = (n: HtmlNode | null, name: string) => n?.attrs?.find((a) => a.name === name)?.value;

/** What a paragraph is in at the top of the flow: its outermost table, or itself. */
function placeOf(b: Block): unknown { let c = b.cell; while (c?.table.parent) c = c.table.parent; return c?.table ?? b; }

/** A part of the file with relations of its own. */
/** Mostly Chinese or Japanese: over a grid Word's single line of it is as high as its letters (as read, convert.ts). */
const east = (b: Block): boolean => 2 * (b.text.match(/[\u3040-\u30ff\u3400-\u9fff\uf900-\ufaff]/g)?.length ?? 0) > (b.text.match(/\p{L}/gu)?.length ?? 0);

class Part {
  rels: { id: string; type: string; target: string; external?: boolean }[] = [];
  rel(type: string, target: string, external = false): string {
    const has = this.rels.find((r) => r.target === target && r.type === type);
    if (has) return has.id;
    this.rels.push({ id: `rId${this.rels.length + 1}`, type, target, ...(external ? { external } : {}) });
    return this.rels[this.rels.length - 1].id;
  }
  get xml() {
    return `${HEAD}<Relationships xmlns="${PKG}/relationships">${this.rels.map((r) => `<Relationship Id="${r.id}" Type="${/^http/.test(r.type) ? r.type : `${REL}/${r.type}`}" Target="${esc(r.target)}"${r.external ? ' TargetMode="External"' : ''}/>`).join('')}</Relationships>`;
  }
}

/** Notes of one kind: their numbers in Word's own count, where they follow one. */
interface Notes { ids: Map<string, number>; blocks: Map<string, Block[]>; signs: Map<string, string>; auto: Map<string, { fmt: CounterStyle; n: number; place: unknown }>; splits: Set<unknown>; called: Set<string> }

/** `last`: where the lines that stand in the middle start, by the paragraph's `data-pagehtml-block`: only the layout knows. */
/** `details`: what the file says of itself. A `title` beside it is for a file that has none. */
export interface ExportOptions { title?: string; details?: FileDetails; lang?: string; last?: ReadonlyMap<string, LastLines> }

/** The file's own details, in the order of Word's list. */
const core = (d: FileDetails) => ([['title', 'dc'], ['subject', 'dc'], ['keywords', 'cp'], ['description', 'dc'], ['category', 'cp']] as const).map(([k, ns]) => (d[k] ? `<${ns}:${k}>${esc(d[k])}</${ns}:${k}>` : '')).join('');

export function toDocx(doc: Doc, page: PageSetup, o: ExportOptions = {}): Exported {
  // Word has no file with no paragraph in it. This one has the look the document gives it.
  if (!doc.blocks.length) doc = new Doc(readHtml(`<body dir="${page.direction ?? 'rtl'}"><p><br></p></body>`).blocks);
  return new Exporter(doc, page, o).run();
}

class Exporter {
  private report = new Map<string, number>();
  private zip = Zip.empty();
  private main = new Part();
  private fontOf: ReturnType<typeof fontNames>;
  private fonts = new Set<string>();
  private styles: DocStyle[];
  private styleIds = new Map<DocStyle, string>();
  private paraStyles = new Map<DocStyle | undefined, { p: Props; r: Props }>();
  private charStyles = new Map<string, { style: DocStyle; id: string; r?: Props; b?: Block }>();
  private marks = new Map<string, string>();
  private markId = 0;
  private pictures = new Map<string, string>();
  private drawings = 0;
  private lists = new Lists();
  private counted: Counted;
  private list: { key: unknown; abstract: number; num: number; levels: Map<number, { kind: string; n: number; start: number; end: number }> } | null = null;
  private foot: Notes;
  private end: Notes;
  private lang: string;
  private pageHeight: number;
  private parts: string[] = [];

  constructor(private doc: Doc, private page: PageSetup, private o: ExportOptions) {
    let id = -1;
    for (const [name, blocks] of Object.entries(page.running ?? {})) this.running.set(name, blocks.map((b) => ({ ...b, id: id--, version: 0 })));
    this.fontOf = fontNames(doc);
    this.counted = new Counted(doc, this.lists, FMT, (chain) => this.font(chain, []), () => this.lacks('counted'));
    this.styles = docStyles(doc);
    const lang = o.lang?.split('-')[0];
    this.lang = !lang || lang === 'he' ? 'he-IL' : o.lang!;
    const m = page.margin;
    this.pageHeight = (page.height ?? 1122.5) - (m.top ?? 96) - (m.bottom ?? 96);
    this.foot = this.notes((b) => b.note, (r) => r.note, true);
    this.end = this.notes((b) => b.endnote, (r) => r.note);
    this.hyphens = doc.blocks.some((b) => b.format?.hyphens === 'auto');
    this.grid = this.gridOf(doc.blocks);
    const css = stylesheetOf(doc).join('\n');
    this.gridInCells = this.grid > 0 && doc.blocks.some((b) => b.cell && b.format?.lineStep);
    this.older = /--pagehtml-line-breaking\s*:\s*greedy/.test(css) && !/--pagehtml-word-space-min\s*:\s*\d/.test(css);
    const looks = paragraphStyles(doc);
    for (let i = 0; i < doc.blocks.length; i++) {
      const c = contentsAt(doc, i, looks);
      if (!c) continue;
      this.contents.set(doc.blocks[c.from].id, { opens: c.of ? `TOC \\h \\z \\c "${c.of}"` : `TOC \\o "1-${c.levels}" \\h \\z \\u` });
      this.contents.set(doc.blocks[c.to - 1].id, { ...this.contents.get(doc.blocks[c.to - 1].id), closes: true });
      i = c.to - 1;
    }
    for (let i = 0; i < doc.blocks.length; i++) {
      const c = indexAt(doc, i, looks), books = !!c && indexOrder(looks) === 'books';
      if (!c) continue;
      this.contents.set(doc.blocks[c.from].id, { opens: `INDEX${c.letters ? ' \\h "A"' : ''}${c.tabs ? ' \\e "\t"' : ''} \\c "${columnsAt(doc, i)?.columns.count ?? 1}" \\z "${this.lang.startsWith('he') ? 1037 : 1033}"`, ...(books ? { lock: true as const } : {}) });
      if (books) this.lacks('index-order');
      this.contents.set(doc.blocks[c.to - 1].id, { ...this.contents.get(doc.blocks[c.to - 1].id), closes: true });
      i = c.to - 1;
    }
    const list = bibliographyAt(doc, looks);
    if (list && sourcesOf(doc).length) {
      this.contents.set(doc.blocks[list.from].id, { opens: `BIBLIOGRAPHY \\l ${this.lang.startsWith('he') ? 1037 : 1033}` });
      this.contents.set(doc.blocks[list.to - 1].id, { ...this.contents.get(doc.blocks[list.to - 1].id), closes: true });
    }
    // Endnotes with text after them are those of a part of the document: Word has them at the end of each section.
    let seen = false;
    for (const b of doc.blocks) { if (b.endnote !== undefined) seen = true; else if (b.note === undefined && seen) { this.endsAt.add(placeOf(b)); seen = false; } }
  }

  /** Words are parted at the ends of lines, in some of the document. */
  private hyphens = false;
  /** The grid of lines of most of the file's paragraphs, px; 0: none. */
  private grid = 0;
  /** Lines that break one after another, with spaces that never shrink, are those of Word 2010 and before. Its tables are placed by the words in them, and its cells may be on the grid. */
  private older = false;
  private gridInCells = false;
  /** What most of the blocks stand on: a step is the grid's by the multiple of the line. */
  private multiple(b: Block): number {
    const c = blockLook(this.doc, b);
    return c && !c.lineMin && 'factor' in c.lineHeight ? c.lineHeight.factor / (east(b) ? 1 : singleLine(plainFont(this.tallAs(b)))) : 1;
  }
  private gridOf(blocks: readonly Block[]): number {
    const by = new Map<number, number>();
    for (const b of blocks) if (b.format?.lineStep && !b.cell) {
      const g = Math.round(b.format.lineStep / this.multiple(b) * 15);
      by.set(g, (by.get(g) ?? 0) + b.text.length + 1);
    }
    return ([...by].sort((a, b) => b[1] - a[1])[0]?.[0] ?? 0) / 15;
  }
  /** The lines that open and close a table of contents, by the field Word makes it by. */
  /** `lock`: Word does not make it again. */
  private contents = new Map<number, { opens?: string; closes?: true; lock?: true }>();
  /** What stands first after endnotes: a section starts there. */
  private endsAt = new Set<unknown>();

  private bump(what: string, n = 1) { this.report.set(what, (this.report.get(what) ?? 0) + n); }
  /** What the document has and Word does not, by its name in the one list of them. */
  private lacks(id: GapId) { this.bump(gapNote(id)); }

  // ---- Notes ----------------------------------------------------------------------------

  private notes(of: (b: Block) => string | undefined, calls: (r: Run) => string | undefined, restarts = false): Notes {
    const out: Notes = { ids: new Map(), blocks: new Map(), signs: new Map(), auto: new Map(), splits: new Set(), called: new Set() };
    for (const b of this.doc.blocks) { const id = of(b); if (id !== undefined) out.blocks.set(id, [...(out.blocks.get(id) ?? []), b]); }
    if (!out.blocks.size) return out;
    const order: { id: string; sign: string; b: Block }[] = [];
    for (const b of this.doc.blocks) {
      if (of(b) !== undefined) continue;
      for (const r of b.runs ?? []) {
        const id = calls(r);
        if (id === undefined || !out.blocks.has(id)) continue;
        const sign = b.text.slice(r.start, r.end);
        // A call may stand in several runs.
        if (out.ids.has(id)) { if (order[order.length - 1]?.id === id) { order[order.length - 1].sign += sign; out.signs.set(id, order[order.length - 1].sign.trim()); } continue; }
        out.ids.set(id, out.ids.size + 1);
        order.push({ id, sign, b });
        out.signs.set(id, sign.trim());
      }
    }
    // Word counts by itself where the signs are a count, and starts again, or in another format,
    // where a section starts: a section is made there. A sign of another kind goes as it is.
    const first = (sign: string) => (Object.keys(FMT) as CounterStyle[]).find((f) => f !== 'pagehtml-daf' && formatCounter(1, f) === sign);
    let fmt: CounterStyle = 'decimal', n = 0, last: unknown;
    // Of several areas (`--pagehtml-note-area`), Word counts one: the ordinary, or the first there is. The others have their signs.
    const areaOf = (id: string) => out.blocks.get(id)![0].format?.noteArea ?? '', main = order.some((x) => areaOf(x.id) === '') ? '' : order.length ? areaOf(order[0].id) : '';
    for (const x of order) {
      if (areaOf(x.id) !== main) continue;
      const sign = x.sign.trim(), place = placeOf(x.b);
      let is: boolean = n > 0 && sign === formatCounter(n + 1, fmt, this.page.cleanNumbers);
      const f: CounterStyle | undefined = is ? undefined : first(sign);
      if (f && (!n || (restarts && place !== last && !this.page.noteRestart))) { if (n) out.splits.add(place); fmt = f; n = 0; is = true; }
      last = place;
      // Counted again on each page, the signs follow the pages, which Word has its own of.
      if (!is && restarts && this.page.noteRestart && n && Array.from({ length: 500 }, (_x, i) => formatCounter(i + 1, fmt, this.page.cleanNumbers)).includes(sign)) { is = true; }
      if (is) out.auto.set(x.id, { fmt, n: ++n, place });
    }
    return out;
  }

  /** The line above the footnotes, when `@footnote` says how it looks: a paragraph with a border, as high as the room under it. */
  private noteRule(file: Part): string | undefined {
    const { page } = this, kinds = [page.kinds, ...Object.values(page.named)].flatMap(({ size: _s, ...k }) => Object.values(k)), all = new Set(kinds.map((k) => JSON.stringify(!k?.notes || k.notes.plain ? null : { ...k.notes, columns: undefined }))), a = [page.kinds.right, ...kinds].find((k) => k?.notes && !k.notes.plain)?.notes;
    // The line as Word draws its own: only the room it takes is said.
    if (a && !a.content && !a.clip && !a.line.style && Math.abs(a.line.width * 0.75 - 0.5) < 0.05 && /^(#000(000)?|black)$/i.test(a.line.color) && a.below * 0.75 >= 3.95 && all.size === 1) return `<w:p><w:pPr><w:spacing w:before="0" w:after="${tw(Math.max(0, a.below - 16 / 3))}" w:line="${Math.round((a.above * 0.75 + 4.5) * 20)}" w:lineRule="exact"/></w:pPr><w:r><w:separator/></w:r></w:p>`;
    if (!a) return undefined;
    const parts = a.line.width > 0 ? noteLine(a, this.column, page.direction === 'rtl') : [], at = parts[0], below = Math.max(1, a.below * 0.75);
    // Word has no line with something in its middle: what stands on it goes, and the line does not.
    const c = a.content, held = c?.parts.flatMap((p) => ('element' in p ? [p.element] : []))[0], blocks = held === undefined ? undefined : this.running.get(held), says = c && held === undefined ? c.parts.map((p) => ('text' in p ? p.text : '')).join('').trim() : '';
    if (all.size > 1 || parts.length > 1 || (parts.length && (blocks?.length || says))) this.lacks('note-line');
    if (blocks?.length) return this.flow(blocks, file, undefined, this.column);
    if (c && says) {
      const rtl = c.dir === 'rtl', run = byDirection(says, rtl).map((d) => `<w:r>${rPr({ ...runProps(c.style, this.font(c.style.fontFamily, [])), ...(d.rtl ? { rtl: '<w:rtl/>' } : {}) })}${this.words(says.slice(d.start, d.end))}</w:r>`).join('');
      return `<w:p><w:pPr>${rtl ? '<w:bidi/>' : ''}<w:spacing w:before="${tw(a.above)}" w:after="${tw(a.below)}" w:line="${tw(c.lineHeight)}" w:lineRule="exact"/><w:jc w:val="${c.align === 'center' ? 'center' : (c.align === 'right') === rtl ? 'left' : 'right'}"/></w:pPr>${run}</w:p>`;
    }
    return `<w:p><w:pPr>${at ? `<w:pBdr>${line('top', a.line.width, a.line.color, 0, a.line.style)}</w:pBdr>` : ''}<w:spacing w:before="${tw(a.above)}" w:after="0" w:line="${Math.round(below * 20)}" w:lineRule="exact"/>${at ? `<w:ind w:left="${tw(at.x)}" w:right="${tw(Math.max(0, this.column - at.x - at.width))}"/>` : ''}</w:pPr></w:p>`;
  }

  /** What an area of notes is called: the words on its line, or its name in the file. */
  private areaTitle(name: string): string {
    for (const kinds of [this.page.kinds, ...Object.values(this.page.named)]) for (const k of Object.values(kinds)) {
      const parts = (k as PageKind | undefined)?.areas?.of?.[name]?.content?.parts, says = parts?.map((p) => ('text' in p ? p.text : '')).join('').trim();
      if (says) return says;
    }
    return name;
  }

  private notesXml(kind: 'footnote' | 'endnote', notes: Notes): void {
    const part = new Part(), body: string[] = [];
    const rule = (id: number, type: string, x: string) => `<w:${kind} w:type="${type}" w:id="${id}"><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:${x}/></w:r></w:p></w:${kind}>`;
    const separator = (id: number, type: string) => { const own = kind === 'footnote' ? this.noteRule(part) : undefined; return own ? `<w:footnote w:type="${type}" w:id="${id}">${own}</w:footnote>` : rule(id, type, type); };
    for (const [id, n] of notes.ids) body.push(`<w:${kind} w:id="${n}">${this.flow(notes.blocks.get(id)!, part, undefined, this.column, { kind, sign: notes.signs.get(id)!, auto: notes.auto.has(id), area: kind === 'footnote' ? notes.blocks.get(id)![0].format?.noteArea : undefined })}</w:${kind}>`);
    this.part(`${kind}s`, `<w:${kind}s ${NS}>${separator(-1, 'separator')}${separator(0, 'continuationSeparator')}${body.join('')}</w:${kind}s>`, part);
    for (const id of notes.blocks.keys()) if (!notes.ids.has(id)) this.bump(kind.startsWith('end') ? say('export.endnote-uncalled') : say('export.footnote-uncalled'));
  }

  // ---- Styles ---------------------------------------------------------------------------

  /** The style of a paragraph. An item with a list inside it holds its text with no element around it: the style is on the item. */
  private styleOf(b: Block, as?: Wrap) {
    if (as) return styleOf({ ...b, element: as }, this.styles);
    const n = b.source?.node as HtmlNode | undefined;
    return styleOf(!elementOf(b) && n?.tagName === 'li' && !isEndnote(n) ? { ...b, element: { tag: 'li', attrs: (n.attrs ?? []).map((a) => ({ name: a.name, value: a.value })) } } : b, this.styles);
  }
  private wordName(s: DocStyle) {
    const level = headingLevel(s.name);
    return isNormal(s.name) ? 'Normal' : level ? `heading ${level}` : s.name;
  }

  /** The heading a style is of, by its name or by the element all its paragraphs are. */
  private levelOf(s: DocStyle): number { return +(/^heading ([1-9])$/i.exec(this.wordName(s))?.[1] ?? /^h([1-6])$/.exec(this.kinds.get(s) ?? '')?.[1] ?? 0); }
  /** The element all of a style's paragraphs are, or nothing when they differ. */
  private kinds = new Map<DocStyle, string>();

  private prepareStyles() {
    const taken = new Set<string>(), first = new Map<DocStyle, { b: Block; rtl: number }>(), all = [...this.doc.blocks, ...[...this.running.values()].flat()];
    for (const b of all) {
      const s = this.styleOf(b);
      if (!s || s.kind !== 'paragraph') continue;
      this.kinds.set(s, (this.kinds.get(s) ?? b.type) === b.type ? b.type : '');
      const f = first.get(s), turn = b.dir === 'rtl' ? 1 : -1;
      if (!f) first.set(s, { b, rtl: turn }); else { f.rtl += turn; if ((f.b.cell || f.b.note !== undefined || f.b.format?.marker) && !b.cell && b.note === undefined && !b.format?.marker) f.b = b; }
    }
    let k = 0;
    for (const s of this.styles) {
      const name = this.wordName(s), level = /^heading ([1-9])$/i.exec(name)?.[1];
      let id = /^normal$/i.test(name) ? 'Normal' : level ? `Heading${level}` : /^[A-Za-z][\w ]*$/.test(name) ? name.replace(/ (\w)/g, (_x, c: string) => c.toUpperCase()).replace(/ /g, '') : `Style${++k}`;
      while (taken.has(id)) id = `Style${++k}`;
      taken.add(id);
      this.styleIds.set(s, id);
      if (s.kind === 'text') { this.charStyles.set(s.className!, { style: s, id }); continue; }
      const f = first.get(s), b = f?.b ?? this.doc.blocks[0], c = this.look(b, s);
      const rtl = f ? f.rtl > 0 : this.page.direction === 'rtl' || b.dir === 'rtl';
      this.paraStyles.set(s, this.styleProps(rtl === (c.direction === 'rtl') ? c : { ...c, direction: rtl ? 'rtl' : 'ltr', marginLeft: c.marginRight, marginRight: c.marginLeft }, this.nameIn(s) ?? this.font(c.fontFamily, [])));
    }
    if (!taken.has('Normal')) {
      const b = this.doc.blocks[0], c = blockLook(this.doc, { ...b, element: { tag: 'p', attrs: b.dir === 'rtl' ? [{ name: 'dir', value: 'rtl' }] : [] } })!;
      this.paraStyles.set(undefined, this.styleProps(c, this.font(c.fontFamily, [])));
    }
    for (const b of all) for (const r of b.runs ?? []) for (const w of r.style.wrap ?? []) for (const x of classesOf(w)) { const s = this.charStyles.get(x); if (s && !s.b) s.b = b; }
    for (const [className, s] of this.charStyles) {
      const b = s.b ?? this.doc.blocks.find((x) => x.format) ?? this.doc.blocks[0], base = b.format!.base;
      const t = inTextStyle(this.doc, b, base, className), all = runProps(t, this.nameIn(s.style) ?? this.font(t.fontFamily, t.wrap ?? [], b));
      s.r = Object.fromEntries(Object.keys(s.style.css).flatMap((p) => OF_CSS[p] ?? []).map((p) => [p, all[p]]));
    }
  }
  /** The style alone, on a paragraph of this one's place. */
  private look(b: Block, s: DocStyle): Computed { return blockLook(this.doc, { ...b, element: withParagraphStyle(b, s).element })!; }
  private nameIn(s: DocStyle) { const w = s.css['--pagehtml-source-font']?.replace(/^["']|["']$/g, ''); return w && this.font([w], []); }
  private styleProps(c: Computed, font: string) {
    const rtl = c.direction === 'rtl', { shd: _, ...r } = runProps({ ...c, backgroundColor: undefined }, font);
    const left = c.marginLeft + c.paddingLeft + edge(c.borderLeft), right = c.marginRight + c.paddingRight + edge(c.borderRight);
    return { p: paraProps(c, { start: rtl ? right : left, end: rtl ? left : right, before: c.marginTop, after: c.marginBottom, font, han: this.han }), r };
  }
  /** The font most of a paragraph's letters are in, whose height is Word's single line (as convert.ts reckons it). */
  private tallAs(b: Block): string {
    const letters = new Map<string, number>(), base = b.format!.base;
    for (const r of b.runs ?? []) {
      if (r.image) continue;
      const font = this.font(r.style.fontFamily, r.style.wrap ?? [], b);
      letters.set(font, (letters.get(font) ?? 0) + (b.text.slice(r.start, r.end).match(/\p{L}/gu)?.length ?? 0) + (r.end - r.start) * 1e-4);
    }
    return [...letters].sort((x, y) => y[1] - x[1])[0]?.[0] ?? this.font(base.fontFamily, base.wrap ?? [], b);
  }
  private font(chain: string[], wraps: readonly Wrap[], b?: Block): string {
    const name = this.fontOf(chain, wraps, b);
    this.fonts.add(plainFont(name));
    return name;
  }

  private get sheet() { return stylesheetOf(this.doc); }
  private tableIds = new Map<string, string>();
  private tableStyleId(className: string): string {
    let id = this.tableIds.get(className);
    if (!id) this.tableIds.set(className, id = `Table${this.tableIds.size + 1}`);
    return id;
  }

  private tableSays = new Map<string, string[]>();
  private styleNames = new Map<TablePos, string>();
  /** What the style of the block's table says of its text. */
  private saidByTable(b: Block): string[] {
    if (!b.cell) return [];
    let name = this.styleNames.get(b.cell.table);
    if (name === undefined) this.styleNames.set(b.cell.table, name = tableStyleOf(this.doc, b.cell.table).className ?? '');
    if (!name) return [];
    let keys = this.tableSays.get(name);
    if (!keys) this.tableSays.set(name, keys = [...new Set(Object.values(tableStyleLook(this.sheet, name)).flatMap((x) => Object.keys((x as { text?: Record<string, string> }).text ?? {})).flatMap((k) => OF_CSS[k] ?? []))]);
    return keys;
  }

  private stylesXml() {
    const latin = 'en-US', base = this.paraStyles.get(undefined);
    const out = [`<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="Times New Roman" w:cs="Times New Roman"/><w:lang w:val="${latin}" w:eastAsia="${latin}" w:bidi="${this.lang}"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults>`];
    if (base) out.push(`<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/>${pPr(base.p)}${rPr(base.r)}</w:style>`);
    for (const s of this.styles) {
      const id = this.styleIds.get(s)!, para = s.kind === 'paragraph', name = this.wordName(s), level = /^heading ([1-9])$/i.exec(name)?.[1];
      const parent = this.styles.find((x) => x !== s && x.kind === s.kind && x.name === s.parent);
      // What a style shares with the one it is based on is left to that one: a change there goes on to it in Word too.
      const own = (key: 'p' | 'r') => (para ? over(this.paraStyles.get(s)![key], parent ? this.paraStyles.get(parent)![key] : {}) : key === 'r' ? over2(this.charStyles.get(s.className!)!.r!, parent && this.charStyles.get(parent.className!)!.r!) : {});
      const p = own('p');
      const head = para && this.levelOf(s);
      if (head) p.outlineLvl = `<w:outlineLvl w:val="${head - 1}"/>`;
      // Based on a heading, and not one itself.
      else if (para && parent) p.outlineLvl = '<w:outlineLvl w:val="9"/>';
      out.push(`<w:style w:type="${para ? 'paragraph' : 'character'}"${id === 'Normal' ? ' w:default="1"' : ''}${id === 'Normal' || level || (para ? OF_WORD : OF_WORD_TEXT).test(name) ? '' : ' w:customStyle="1"'} w:styleId="${id}"><w:name w:val="${esc(name)}"/>${parent ? `<w:basedOn w:val="${this.styleIds.get(parent)}"/>` : ''}${id === 'Normal' ? '' : '<w:uiPriority w:val="1"/>'}<w:qFormat/>${pPr(p)}${rPr(own('r'))}</w:style>`);
    }
    out.push(...tableStylesXml(this.sheet, (c) => this.tableStyleId(c), (v) => themed(v, this.theme)));
    return `<w:styles ${NS}>${out.join('')}</w:styles>`;
  }

  // ---- Text -----------------------------------------------------------------------------

  /** What a run says past its paragraph's style, on the line, in the script it is in. */
  /** A run's properties, with those it had before a change of its look. */
  private runXml(b: Block, s: InlineStyle, base: Props, rtl: boolean, text = ''): string {
    const now = this.runNow(b, s, base, rtl, text), was = wasOf(lookChangeOf(s));
    if (!was) return now;
    const old = `<w:rPrChange${this.by(was.author, was.time)}>${this.runNow(b, formerStyle(this.doc, b, s), base, rtl, text) || '<w:rPr/>'}</w:rPrChange>`;
    return now ? now.replace(/<\/w:rPr>$/, `${old}</w:rPr>`) : `<w:rPr>${old}</w:rPr>`;
  }
  private runNow(b: Block, s: InlineStyle, base: Props, rtl: boolean, text: string): string {
    const flat = s.verticalAlign === 'baseline' ? s : raised(this.doc, b, s, 'baseline');
    const all = runProps(flat, this.font(s.fontFamily, s.wrap ?? [], b));
    const named = (s.wrap ?? []).flatMap(classesOf).map((c) => this.charStyles.get(c)).filter((x) => x).pop();
    const p = over(all, named ? laid(base, named.r!) : base);
    // What the style of its table would say is said here, or it would show where the run is plain.
    for (const k of this.saidByTable(b)) p[k] ??= all[k];
    // A style's letters show what is under them, and these do not.
    if (p.color && !p.textFill && (base.textFill || named?.r?.textFill)) p.textFill = fillOf(s.color, colorOf);
    if (named) p.rStyle = `<w:rStyle w:val="${named.id}"/>`;
    if (s.verticalAlign !== 'baseline') p.vertAlign = `<w:vertAlign w:val="${s.verticalAlign === 'super' ? 'superscript' : 'subscript'}"/>`;
    if (rtl) p.rtl = '<w:rtl/>';
    if (hiddenText(s) || b.format?.hidden) p.vanish = '<w:vanish/>';
    const east = /[\u3000-\u9fff\uac00-\ud7a3\uf900-\ufaff\uff00-\uffef]/.test(text), lang = s.lang, short = lang.split('-')[0];
    if (lang && rtl && short !== this.lang.split('-')[0] && !/^(en|fr|de|ru|es|it)$/.test(short)) p.lang = `<w:lang w:bidi="${esc(lang)}"/>`;
    else if (lang && !rtl && lang !== 'en-US' && short !== 'en' && !/^(he|ar|fa|yi)$/.test(short)) p.lang = east ? `<w:lang w:eastAsia="${esc(lang)}"/>` : /^(th|hi|mr|sa)$/.test(short) ? `<w:lang w:bidi="${esc(lang)}"/>` : `<w:lang w:val="${esc(lang)}"/>`;
    // Chinese characters are drawn by the language they are in: the family that has them says which.
    const said = east && !p.lang ? s.fontFamily.map((f) => EAST[f]).find((x) => x) : undefined;
    if (said) p.lang = `<w:lang w:eastAsia="${said}"/>`;
    // Thai and Devanagari are Word's complex scripts too, though they run from the left.
    if (/[\u0900-\u097f\u0e00-\u0e7f]/.test(text)) p.rtl = '<w:cs/>';
    return rPr(p);
  }

  private words(text: string): string {
    let out = '';
    for (const x of text.split(/([\n\t\u00ad\u2011])/)) {
      if (!x) continue;
      const t = x === '\n' || x === '\t' || x === '\u00ad' || x === '\u2011' ? '' : esc(x);
      out += x === '\n' ? '<w:br/>' : x === '\t' ? '<w:tab/>' : x === '\u00ad' ? '<w:softHyphen/>' : x === '\u2011' ? '<w:noBreakHyphen/>' : t && `<w:t xml:space="preserve">${t}</w:t>`;
    }
    return out;
  }

  private marked = new Set<string>();
  private mark(id: string): string {
    const has = this.marks.get(id);
    if (has) return has;
    let name = id.replace(/[^\p{L}\p{N}_.=-]/gu, '_').slice(0, 40);
    if (!/^[\p{L}_]/u.test(name)) name = `b${name}`.slice(0, 40);
    const used = new Set(this.marks.values());
    for (let k = 2, at = name; used.has(name); k++) name = `${at.slice(0, 36)}_${k}`;
    this.marks.set(id, name);
    return name;
  }

  // Tracked changes and comments.
  private revision = 0;
  private who(w: Wrap): string {
    return this.by(authorOf(w), w.attrs.find((a) => a.name === 'datetime')?.value ?? '');
  }
  private by(author: string, time: string): string {
    return ` w:id="${++this.revision}" w:author="${esc(author)}"${/^\d{4}-\d\d-\d\dT\d\d:\d\d/.test(time) ? ` w:date="${esc(time)}"` : ''}`;
  }
  /** Runs, in the changes their text is in. */
  private changed(s: InlineStyle, xml: string): string {
    const ins = changeOf(s, 'ins'), del = changeOf(s, 'del');
    const moved = (w: Wrap) => w.attrs.find((a) => a.name === 'data-pagehtml-move')?.value, out = del && moved(del), into = ins && moved(ins);
    if (out) xml = `<w:moveFrom${this.who(del!)} w:of="${esc(out)}">${xml}</w:moveFrom>`;
    else if (del) xml = `<w:del${this.who(del)}>${xml.replace(/<(\/?)w:t(?=[ >])/g, '<$1w:delText').replace(/<(\/?)w:instrText(?=[ >])/g, '<$1w:delInstrText')}</w:del>`;
    return into ? `<w:moveTo${this.who(ins!)} w:of="${esc(into)}">${xml}</w:moveTo>` : ins ? `<w:ins${this.who(ins)}>${xml}</w:ins>` : xml;
  }
  /** Each side of a move stands in a range with its name, from its first text to its last. */
  private moves(xml: string): string {
    const at = new Map<string, { kind: string; name: string; from: number; to: number; who: string }>();
    for (const m of xml.matchAll(/<w:move(From|To) ([^>]*?) w:of="([^"]*)">/g)) {
      const key = `${m[1]} ${m[3]}`, to = xml.indexOf(`</w:move${m[1]}>`, m.index!) + `</w:move${m[1]}>`.length, x = at.get(key);
      if (x) x.to = to; else at.set(key, { kind: m[1], name: m[3], from: m.index!, to, who: m[2].replace(/^w:id="\d+" /, '') });
    }
    const put = [...at.values()].flatMap((x) => { const id = ++this.revision; return [{ at: x.from, xml: `<w:move${x.kind}RangeStart w:id="${id}" ${x.who} w:name="move_${x.name.replace(/\W/g, '_')}"/>` }, { at: x.to, xml: `<w:move${x.kind}RangeEnd w:id="${id}"/>` }]; }).sort((a, b) => b.at - a.at);
    for (const p of put) xml = xml.slice(0, p.at) + p.xml + xml.slice(p.at);
    return xml.replace(/(<w:move(?:From|To) [^>]*?) w:of="[^"]*">/g, '$1>');
  }
  private noted = new Map<string, { ids: number[]; from: [number, number]; to: [number, number] }>();
  private review() {
    const all = commentsOf(this.doc), xml: string[] = [], more: string[] = [];
    const rtl = (t: string) => /[\u0590-\u08ff]/.test(t);
    let n = 0;
    const part = new Part();
    for (const [id, every] of commentPlaces(this.doc)) {
      const c = all.get(id);
      if (!c) continue;
      // Around text rather than on a place, and all of it in one flow: of the text, or of one note.
      const text = every.filter((p) => p.end > p.start), flow = (p: { block: number }) => this.doc.get(p.block).note, places = (text.length ? text : every).filter((p, _k, of) => flow(p) === flow(of[0]));
      const first = n, z = places[places.length - 1], para = (k: number) => (0x10000001 + k).toString(16).toUpperCase();
      for (const x of [c, ...c.replies]) {
        const time = /^\d{4}-/.test(x.time) ? ` w:date="${esc(x.time)}"` : '';
        let list: SaidLine['list'], num = 0;
        const lines = (x.lines ?? linesOfText(x.text)).map((l, i, of) => {
          if (l.list && l.list !== list) { const made = this.lists.add(); num = made.num; this.lists.abstracts[made.abstract].set(0, levelXml({ level: 0, start: 1, fmt: l.list === 'ul' ? 'bullet' : 'decimal', text: l.list === 'ul' ? '•' : '%1.', tail: '\t', ind: '<w:ind w:start="360" w:hanging="360"/>' })); }
          list = l.list;
          const run = (r: SaidRun) => { const pr = `${r.bold ? '<w:b/><w:bCs/>' : ''}${r.italic ? '<w:i/><w:iCs/>' : ''}${r.href ? '<w:color w:val="0563C1"/>' : ''}${r.underline || r.href ? '<w:u w:val="single"/>' : ''}${rtl(r.text) ? '<w:rtl/>' : ''}`, t = `<w:r>${pr ? `<w:rPr>${pr}</w:rPr>` : ''}<w:t xml:space="preserve">${esc(r.text)}</w:t></w:r>`; return r.href ? `<w:hyperlink r:id="${part.rel('hyperlink', r.href, true)}">${t}</w:hyperlink>` : t; };
          const pr = `${list ? `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${num}"/></w:numPr>` : ''}${l.runs.some((r) => rtl(r.text)) ? '<w:bidi/>' : ''}`;
          return `<w:p${i === of.length - 1 ? ` w14:paraId="${para(n)}"` : ''}>${pr ? `<w:pPr>${pr}</w:pPr>` : ''}${l.runs.map(run).join('')}</w:p>`;
        });
        xml.push(`<w:comment w:id="${n}" w:author="${esc(x.author)}"${time}>${lines.join('')}</w:comment>`);
        more.push(`<w15:commentEx w15:paraId="${para(n)}"${n > first ? ` w15:paraIdParent="${para(first)}"` : ''} w15:done="${c.done ? 1 : 0}"/>`);
        n++;
      }
      this.noted.set(id, { ids: Array.from({ length: n - first }, (_, k) => first + k), from: [places[0].block, places[0].start], to: [z.block, z.end] });
    }
    if (!n) return;
    const own = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" mc:Ignorable="w14 w15"';
    const w = NS.replace(/ xmlns:(?:mc|w14|w15)="[^"]*"| mc:Ignorable="[^"]*"/g, '');
    this.part('comments', `<w:comments ${w} ${own}>${xml.join('')}</w:comments>`, part);
    this.part('commentsExtended', `<w15:commentsEx ${own}>${more.join('')}</w15:commentsEx>`);
    this.main.rel('comments', 'comments.xml');
    this.main.rel('http://schemas.microsoft.com/office/2011/relationships/commentsExtended', 'commentsExtended.xml');
  }

  /** A comment on a place: it opens, closes and is called there. */
  private pointed(id: string): string[] {
    const c = this.noted.get(id);
    return !c || c.from[0] !== c.to[0] || c.from[1] !== c.to[1] ? [] : [...c.ids.map((x) => `<w:commentRangeStart w:id="${x}"/>`), ...c.ids.map((x) => `<w:commentRangeEnd w:id="${x}"/><w:r><w:commentReference w:id="${x}"/></w:r>`)];
  }

  private inline(b: Block, part: Part, base: Props, width: number, skip = 0, from = 0, mid?: Middle): string {
    const rtl = b.dir === 'rtl', out: string[] = [];
    // A break at the very end only ends the last line, in CSS; Word would start another.
    const text = b.text.endsWith('\n') ? b.text.slice(0, -1) : b.text;
    const runs: Run[] = b.runs?.length ? b.runs : [{ start: 0, end: text.length, style: b.format!.base }];
    // The sign of a note is no letter of the sentence, and takes the direction of what it stands in.
    const spoken = runs.reduce((t, r) => (this.call(r) && r.end > r.start && r.end <= t.length ? t.slice(0, r.start) + '\ufffc'.repeat(r.end - r.start) + t.slice(r.end) : t), text);
    const dirs = byDirection(spoken, rtl), backAt = (at: number) => dirs.find((d) => d.start <= at && at < d.end)?.rtl ?? rtl, anchors = [...(b.anchors ?? [])].filter((a) => !a.id.startsWith(KEEP) && !/^(foot|end)note-/.test(a.id)).sort((x, y) => x.offset - y.offset);
    const kept = (b.anchors ?? []).filter((a) => a.id.startsWith(KEEP)).length;
    if (kept) this.bump(say('export.not-in-format'), kept);
    let at = 0, line = 0;
    const bookmarks = (to: number) => {
      while (mid && line < mid.at.length && mid.at[line] <= to) {
        const x = mid.at[line++], id = this.markId++;
        out.push(`<w:bookmarkStart w:id="${id}" w:name="${lastName(mid.jc, mid.tab, id)}"/><w:bookmarkEnd w:id="${id}"/>${mid.tab ? `<w:r>${x && b.text[x - 1] !== '\n' ? '<w:br/>' : ''}<w:tab/></w:r>` : ''}`);
      }
      while (at < anchors.length && anchors[at].offset <= to) {
        const a = anchors[at++].id, id = a.startsWith(POINT) ? 0 : this.markId++;
        if (a.startsWith(POINT)) out.push(...this.pointed(a.slice(POINT.length)));
        // One name marks one place: of two the browser goes to the first.
        else if (!this.marked.has(a)) { this.marked.add(a); out.push(`<w:bookmarkStart w:id="${id}" w:name="${esc(this.mark(a))}"/><w:bookmarkEnd w:id="${id}"/>`); }
      }
    };
    let link: string | undefined, d = 0;
    // The first line of a table of contents opens the field Word makes it by, and the last closes it.
    const contents = this.contents.get(b.id), mark = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
    if (contents?.opens) out.push(`${contents.lock ? '<w:r><w:fldChar w:fldCharType="begin" w:fldLock="true"/></w:r>' : mark('begin')}<w:r><w:instrText xml:space="preserve"> ${esc(contents.opens)} </w:instrText></w:r>${mark('separate')}`);
    const close = () => { if (link !== undefined) out.push('</w:hyperlink>'); link = undefined; };
    const said = this.noted.size ? [...new Set(runs.flatMap((r) => commentsAt(r.style)))].flatMap((id) => { const c = this.noted.get(id); return c ? [c] : []; }) : [];
    const notes = (from: number, to: number) => {
      for (const c of said) {
        if (c.to[0] === b.id && c.to[1] > from && c.to[1] <= to) out.push(...c.ids.map((x) => `<w:commentRangeEnd w:id="${x}"/><w:r><w:commentReference w:id="${x}"/></w:r>`));
      }
      for (const c of said) if (c.from[0] === b.id && c.from[1] === to) out.push(...c.ids.map((x) => `<w:commentRangeStart w:id="${x}"/>`));
    };
    // A field to fill is a control of Word around its runs.
    let field: string | undefined;
    const into = (f: FormField | null) => {
      if (f?.id === field) return;
      close();
      if (field !== undefined) out.push('</w:sdtContent></w:sdt>');
      field = f?.id;
      if (f) out.push(`<w:sdt>${controlOf(f)}<w:sdtContent>`);
    };
    // What a tool writes is a field of Word around its runs; a place of the index is one after them.
    let made: TextMark | undefined, places: MarkPlace[] = b.runs?.some((r) => r.style.wrap?.some(isTextMark)) ? marksIn(b, 'index') : [];
    const xe = (upTo: number) => {
      const done = places.filter((p) => p.end <= upTo && p.end > skip);
      if (!done.length) return;
      places = places.filter((p) => p.end > upTo);
      close();
      for (const p of done) out.push(`${mark('begin')}<w:r><w:instrText xml:space="preserve"> ${esc(fieldOf(p.mark, this.tagOf)!)} </w:instrText></w:r>${mark('end')}`);
    };
    const works = (m: TextMark | undefined) => {
      if (made && m && m.kind === made.kind && m.value === made.value && m.more === made.more) return;
      if (made) { close(); out.push(mark('end'), made.kind === 'cite' ? '</w:sdtContent></w:sdt>' : ''); made = undefined; }
      const says = m && fieldOf(m, this.tagOf);
      if (!m || !says) return;
      close();
      made = m;
      out.push(m.kind === 'cite' ? `<w:sdt><w:sdtPr><w:citation/></w:sdtPr><w:sdtContent>` : '', `${mark('begin')}<w:r><w:instrText xml:space="preserve"> ${esc(says)} </w:instrText></w:r>${mark('separate')}`);
    };
    let told = -1;
    // Text with its reading above it is one run of Word, that holds the runs of both.
    const read = readingsIn(b).filter((r) => { const of = runs.filter((x) => x.start < r.end && x.end > r.start); return r.end > skip && of.every((x) => !x.ref && !x.image && x.note === undefined && hrefOf(x.style.wrap) === hrefOf(of[0].style.wrap)); });
    let under: { at: number; r: (typeof read)[number] } | undefined;
    const ruby = (upTo: number) => {
      if (!under || under.r.end > upTo) return;
      const { at, r } = under, rt = { ...r.style, fontSize: r.style.fontSize / 2 }, half = Math.max(1, Math.round(rt.fontSize * 1.5)), east = r.style.lang && !/^(he|en|ar)/.test(r.style.lang) ? r.style.lang : 'ja-JP';
      out.push(`<w:r><w:ruby><w:rubyPr><w:rubyAlign w:val="distributeSpace"/><w:hps w:val="${half}"/><w:hpsRaise w:val="${Math.round(r.style.fontSize * 1.5)}"/><w:hpsBaseText w:val="${Math.round(r.style.fontSize * 1.5)}"/><w:lid w:val="${esc(east)}"/></w:rubyPr><w:rt><w:r>${this.runXml(b, rt, base, /[\u0590-\u08ff]/.test(r.text), r.text)}${this.words(r.text)}</w:r></w:rt><w:rubyBase>${out.splice(at).join('')}</w:rubyBase></w:ruby></w:r>`);
      under = undefined;
    };
    for (let i = 0; i < runs.length; i++) {
      const r = runs[i], s = r.style, call = this.call(r);
      if (said.length && r.end > r.start) { notes(told, r.start); told = r.start; }
      if (r.end > skip && r.end > r.start) {
        const m = s.wrap && textMarksOf(s).find((x) => x.kind !== 'index');
        if (!m) works(undefined);
        if (places.length) xe(r.start);
        into(s.wrap ? formOf(s) : null);
        works(m || undefined);
      }
      if (call) {
        close(); bookmarks(r.start);
        const { kind, notes, id } = call, first = !notes.called.has(id), sign = b.text.slice(r.start, r.end), back = backAt(r.start);
        if (first) {
          notes.called.add(id);
          const auto = notes.auto.has(id), pr = this.runXml(b, s, base, back);
          // The marks of direction that keep it apart in Word, in its run; reading the file takes them out (`ownMarks`).
          const [apart, after] = this.apart(spoken, r, rtl, back, r.start > 0 && backAt(r.start - 1));
          out.push(this.changed(s, `<w:r>${pr}${apart}<w:${kind}Reference${auto ? '' : ' w:customMarkFollows="1"'} w:id="${notes.ids.get(id)}"/>${auto ? '' : this.words(notes.signs.get(id)!)}${after}</w:r>`));
        } else if (this.call(runs[i - 1])?.id !== id) { out.push(this.changed(s, `<w:r>${this.runXml(b, s, base, back)}${this.words(sign)}</w:r>`)); this.lacks('called-twice'); }
        continue;
      }
      // A field that shows a page is a link by itself.
      const href = isCall(s.wrap) || (r.ref && r.ref.what !== 'text' && r.ref.what !== 'count') ? undefined : hrefOf(s.wrap);
      if (href !== link) {
        close();
        bookmarks(r.start);
        if (href !== undefined && r.end > skip) {
          const to = href.startsWith('#') ? decodeSafe(href.slice(1)) : undefined;
          if (to === undefined ? /^(https?|mailto|tel|ftp|file):/i.test(href) : to) {
            out.push(to === undefined ? `<w:hyperlink r:id="${part.rel('hyperlink', href, true)}">` : `<w:hyperlink w:anchor="${esc(this.mark(to))}">`);
            link = href;
          }
        }
      }
      if (r.image) { bookmarks(r.start); const x = this.picture(b, r, part, base, width, from); out.push(x && this.changed(s, x)); continue; }
      if (r.ref) {
        const of = this.chapterNow && this.beforePage(runs, i);
        if (of && of.level === this.chapterNow!.level && of.after === this.chapterNow!.after) continue;
        bookmarks(r.start);
        const how = this.runXml(b, s, base, false), run = (x: string) => `<w:r>${how}${x}</w:r>`, t = run(`<w:t>${esc(b.text.slice(r.start, r.end))}</w:t>`);
        const daf = r.ref.what !== 'count' && r.ref.what !== 'text' && r.ref.what !== 'string' && r.ref.style === 'pagehtml-daf';
        if (daf || (r.ref.what === 'count' && r.ref.style === 'pagehtml-daf')) this.lacks('daf');
        if (daf && r.ref.what !== 'all' && !changeOf(s, 'del') && (r.ref.what === 'here' || this.targets.has(r.ref.target))) {
          out.push(this.changed(s, dafField(r.ref.what === 'here' ? 'PAGE' : `PAGEREF ${this.mark(r.ref.target)}`, esc(b.text.slice(r.start, r.end)), (x) => `<w:r>${this.runXml(b, s, base, false)}${x}</w:r>`)));
          continue;
        }
        if (r.ref.what === 'text') this.lacks('target-text');
        const code = r.ref.what === 'count' ? `SEQ ${r.ref.target} \\* ${SWITCH[r.ref.style] === 'Arabic' ? 'ARABIC' : SWITCH[r.ref.style]}${r.ref.same ? ' \\c' : r.ref.set !== undefined ? ` \\r ${r.ref.set}` : ''}` : r.ref.what === 'text' ? '' : r.ref.what === 'string' ? this.styleRef(r.ref.target, r.ref.which) : r.ref.what ? `${r.ref.what === 'here' ? 'PAGE' : 'NUMPAGES'}${r.ref.style === 'decimal' ? '' : ` \\* ${SWITCH[r.ref.style]}`}` : this.targets.has(r.ref.target) ? `PAGEREF ${this.mark(r.ref.target)} \\h` : '';
        // The text of another place is a link to it: Word would need the place marked from end to end.
        // Word counts it anew, and gives it the look of what the field says: the short form has none.
        if (how && code && !changeOf(s, 'del')) out.push(this.changed(s, `${run('<w:fldChar w:fldCharType="begin"/>')}${run(`<w:instrText xml:space="preserve"> ${esc(code)} </w:instrText>`)}${run('<w:fldChar w:fldCharType="separate"/>')}${t}${run('<w:fldChar w:fldCharType="end"/>')}`));
        else out.push(changeOf(s, 'del') || !code ? this.changed(s, t) : `<w:fldSimple w:instr=" ${esc(code)} ">${this.changed(s, t)}</w:fldSimple>`);
        continue;
      }
      const box = checkboxOf(s);
      if (box && r.end > skip) {
        bookmarks(r.start);
        const state = (k: string, c: string) => `<w14:${k} w14:val="${c.codePointAt(0)!.toString(16).toUpperCase().padStart(4, '0')}" w14:font="MS Gothic"/>`;
        for (const t of boxesIn(text, r).map((x) => text.slice(x.start, x.end))) out.push(this.changed(s, `<w:r>${this.runXml(b, s, base, rtl, t)}${this.words(t)}</w:r>`).replace(/^((?:<w:(?:ins|del) [^>]*>)*)([\s\S]*?)((?:<\/w:(?:ins|del)>)*)$/, (_all, a: string, run: string, z: string) => `${a}<w:sdt><w:sdtPr><w14:checkbox><w14:checked w14:val="${box.on ? 1 : 0}"/>${state('checkedState', box.signs[0])}${state('uncheckedState', box.signs[1])}</w14:checkbox></w:sdtPr><w:sdtContent>${run}</w:sdtContent></w:sdt>${z}`));
        continue;
      }
      // Runs of one look in different elements are one run in Word.
      let end = r.end;
      while (runs[i + 1] && sameLook(runs[i], runs[i + 1]) && !this.call(runs[i + 1]) && hrefOf(runs[i + 1].style.wrap) === href && charOf(runs[i + 1].style) === charOf(s) && !checkboxOf(runs[i + 1].style) && reviewOf(runs[i + 1].style) === reviewOf(s)) end = runs[++i].end;
      end = Math.min(end, text.length);
      for (let p = Math.max(r.start, skip); p < end;) {
        bookmarks(p);
        const over = under ? undefined : read.find((x) => x.start <= p && p < x.end);
        if (over) under = { at: out.length, r: over };
        while (dirs[d] && dirs[d].end <= p) d++;
        const q = Math.min(end, dirs[d]?.end ?? end, anchors[at]?.offset ?? end, mid?.at[line] ?? end, ...read.flatMap((x) => [x.start, x.end]).filter((x) => x > p)), t = text.slice(p, q);
        out.push(this.changed(s, `<w:r>${this.runXml(b, s, base, dirs[d]?.rtl ?? rtl, t)}${this.words(t)}</w:r>`));
        ruby(q);
        p = q;
      }
    }
    works(undefined);
    into(null);
    close();
    xe(Infinity);
    if (said.length) notes(told, b.text.length);
    bookmarks(Infinity);
    if (contents?.closes) out.push(mark('end'));
    return out.join('');
  }

  /**
   * The marks of direction before and after a note's sign, `text` with the signs of all calls out of it. Right after a word
   * from right to left in a text from left to right, Word takes a number for the word's own and turns round all that is after
   * it; and in a text from right to left it reads the sign on with a number or another sign beside it, as one number.
   */
  private apart(text: string, r: Run, rtl: boolean, back: boolean, wordBack: boolean): [string, string] {
    const mark = (c: string) => `<w:t>${c}</w:t>`;
    if (!rtl) return [!back && wordBack ? mark('\u200e') : '', ''];
    if (!back) return ['', ''];
    return [/[\d\ufffc][^\p{L}\d\ufffc]*$/u.test(text.slice(0, r.start)) ? mark('\u200f') : '', /^[^\p{L}\s\d\ufffc]?\d/u.test(text.slice(r.end)) ? mark('\u200f') : ''];
  }

  private call(r: Run | undefined): { kind: 'footnote' | 'endnote'; notes: Notes; id: string } | null {
    if (!r) return null;
    if (r.note !== undefined && this.foot.ids.has(r.note)) return { kind: 'footnote', notes: this.foot, id: r.note };
    return r.note !== undefined && this.end.ids.has(r.note) ? { kind: 'endnote', notes: this.end, id: r.note } : null;
  }

  /** What stands at the sides of a paragraph already, by its floats: how much of each. */
  private sides: { block?: Block; left: number; right: number } = { left: 0, right: 0 };

  /** The file of a picture in the zip; undefined: of a kind Word does not take. */
  private media(src: string): string | undefined {
    const m = /^data:image\/(?:x-)?(png|jpe?g|gif|emf|wmf|bmp|tiff);base64,/i.exec(src);
    if (!m) return undefined;
    let target = this.pictures.get(src);
    if (!target) {
      target = `media/image${this.pictures.size + 1}.${m[1].toLowerCase().replace('jpg', 'jpeg')}`;
      const bin = atob(src.slice(m[0].length).replace(/\s/g, ''));
      this.zip.put(`word/${target}`, Uint8Array.from(bin, (c) => c.charCodeAt(0)));
      this.pictures.set(src, target);
    }
    return target;
  }

  /** `from`: what the paragraph's indent takes at the left of its column, which Word measures from. */
  private picture(b: Block, r: Run, part: Part, base: Props, width: number, from: number): string {
    const img = r.image!;
    if (img.math) {
      const m = ommlOf(img.math, this.runXml(b, r.style, base, false)), alone = b.text === '\ufffc' && img.math.attrs?.displaystyle === 'true';
      return alone ? `<m:oMathPara><m:oMathParaPr><m:jc m:val="${{ center: 'center', left: 'left', right: 'right', end: b.dir === 'rtl' ? 'left' : 'right' }[b.format!.align as string] ?? (b.dir === 'rtl' ? 'right' : 'left')}"/></m:oMathParaPr>${m}</m:oMathPara>` : m;
    }
    const svg = readSvg(img.src), target = svg ? undefined : this.media(img.src);
    if (!svg && !target) { this.bump(say('export.image-refused')); return ''; }
    const box = imageBox(img, width, this.pageHeight), { width: w, height: h } = box.image, id = ++this.drawings;
    const size = `cx="${Math.max(1, Math.round(w * 9525))}" cy="${Math.max(1, Math.round(h * 9525))}"`;
    const cut = (img.view ?? []).some((v) => v) ? (['t', 'r', 'b', 'l'] as const).map((k, i) => (img.view![i] ? ` ${k}="${Math.round(img.view![i] * 100000)}"` : '')).join('') : '';
    const turn = `${img.rotate ? ` rot="${Math.round(img.rotate * 60000)}"` : ''}${img.mirror?.x ? ' flipH="1"' : ''}${img.mirror?.y ? ' flipV="1"' : ''}`;
    const l = img.border && Object.values(img.border).find((s) => s?.width), color = l && colorOf(l.color);
    const ln = color ? `<a:ln w="${Math.round(l.width * 9525)}"${l.style === 'double' ? ' cmpd="dbl"' : ''}><a:solidFill><a:srgbClr val="${plainHex(color)}"/></a:solidFill>${l.style === 'dotted' || l.style === 'dashed' ? `<a:prstDash val="${l.style === 'dotted' ? 'sysDot' : 'dash'}"/>` : ''}</a:ln>` : '';
    const light = img.tone && img.tone.light !== 1 ? Math.round(Math.max(-1, Math.min(1, img.tone.light - 1)) * 100000) : 0;
    const paints = `${img.fade !== undefined ? `<a:alphaModFix amt="${Math.round(img.fade * 100000)}"/>` : ''}${img.tone && img.tone.grey >= 0.5 ? '<a:grayscl/>' : ''}${light ? `<a:lum bright="${light}"/>` : ''}`;
    const kept = !changeOf(r.style, 'del');
    if (svg) {
      const s = shapesXml(svg, w, h, (src) => { const t = this.media(src); return t && part.rel('image', t); });
      if (img.rotate || img.mirror || cut) this.lacks('turned-drawing');
      if (paints) this.lacks('toned-drawing');
      const own = `cx="${Math.round(s.w * 9525)}" cy="${Math.round(s.h * 9525)}"`, on = img.place && kept ? onPageXml(img.place, own, id, s.x, s.y) : img.float && kept ? this.anchor(b, r, { ...box, image: { ...box.image, width: s.w, height: s.h } }, width, from, id, own, s) : `<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent ${own}/>`;
      const label = attrOf((img as { node?: HtmlNode }).node ?? null, 'alt');
      return `<w:r>${this.runXml(b, r.style, base, false)}<w:drawing>${on}<wp:docPr id="${id}" name="Shape ${id}"${label ? ` descr="${esc(label)}"` : ''}/><a:graphic><a:graphicData uri="${s.uri}">${s.xml}</a:graphicData></a:graphic></wp:${on.startsWith('<wp:anchor') ? 'anchor' : 'inline'}></w:drawing></w:r>`;
    }
    const open = img.place && kept ? onPageXml(img.place, size, id, box.image.x, box.image.y) : img.float && kept ? this.anchor(b, r, box, width, from, id, size) : `<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent ${size}/>`;
    const says = attrOf((img as { node?: HtmlNode }).node ?? null, 'alt'), alt = says ? ` descr="${esc(says)}"` : '';
    return `<w:r>${this.runXml(b, r.style, base, false)}<w:drawing>${open}<wp:docPr id="${id}" name="Picture ${id}"${alt}/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="Picture ${id}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${part.rel('image', target!)}"${paints ? `>${paints}</a:blip>` : '/>'}${cut ? `<a:srcRect${cut}/>` : ''}<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm${turn}><a:off x="0" y="0"/><a:ext ${size}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${ln}</pic:spPr></pic:pic></a:graphicData></a:graphic></wp:${open.startsWith('<wp:anchor') ? 'anchor' : 'inline'}></w:drawing></w:r>`;
  }

  /** A picture beside the text (beside.ts reads it back): where it stands, from its column's edge and its paragraph's top. */
  private anchor(b: Block, r: Run, box: ImageBox, width: number, from: number, id: number, size: string, by = { x: 0, y: 0 }): string {
    const img = r.image!, m = { left: 0, right: 0, top: 0, bottom: 0, ...img.margin }, spare = img.rotate ? turnedBy(box.image.width, box.image.height, img.rotate) : { x: 0, y: 0 };
    if (this.sides.block !== b) this.sides = { block: b, left: 0, right: 0 };
    const ml = shareOf(m.left, width) - spare.x, mr = shareOf(m.right, width) - spare.x, w = box.image.width + 2 * spare.x, own = ml + w + mr, left = img.float === 'left', beside = this.sides[left ? 'left' : 'right'];
    const { both } = img, near = { left: 0, right: 0, ...img.shapeSides }, lines = !both && own >= width - 1, room = both ? 0 : lines || beside + own <= width + 0.5 ? beside : 0;
    if (!lines && !both) this.sides[left ? 'left' : 'right'] = room + own;
    const x = left ? room + ml : width - room - mr - w, y = m.top - spare.y, e = (n: number) => Math.round(n * 9525), gap = (n: number) => Math.max(0, e(n));
    // One at the paragraph's start is placed from the paragraph's top, one inside it from its line's.
    const start = b.runs!.every((q) => q.start >= r.start || !!q.image?.float || q.end === q.start);
    const middle = (lines || both) && Math.abs(x + w / 2 - width / 2) < 0.6 && from < 0.5;
    // An outline stands away from the picture as far as the text does.
    const away = left ? Math.max(0, mr) : -Math.max(0, ml), corner = (v: number, of: number) => Math.round((v / of) * 21600);
    const wraps = both ? 'bothSides' : left ? 'right' : 'left';
    const around = img.shape && !img.rotate ? `<wp:wrapTight wrapText="${wraps}"><wp:wrapPolygon edited="1">${[...img.shape, ...(JSON.stringify(img.shape[0]) === JSON.stringify(img.shape.at(-1)) ? [] : [img.shape[0]])].map(([px, py], i) => `<wp:${i ? 'lineTo' : 'start'} x="${corner(shareOf(px, box.image.width) - (both ? 0 : away), box.image.width)}" y="${corner(shareOf(py, box.image.height), box.image.height)}"/>`).join('')}</wp:wrapPolygon></wp:wrapTight>` : `<wp:wrapSquare wrapText="${wraps}"/>`;
    const T = gap(y - (img.shapeTop ?? 0)), B = gap(m.bottom - spare.y), L = both ? gap(img.shape ? 0 : ml - shareOf(near.left, own)) : lines || left ? 0 : gap(ml), R = both ? gap(img.shape ? 0 : mr - shareOf(near.right, own)) : lines || !left ? 0 : gap(mr);
    return `<wp:anchor distT="${T}" distB="${B}" distL="${L}" distR="${R}" simplePos="0" relativeHeight="${251658240 + id}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="0"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column">${middle ? '<wp:align>center</wp:align>' : `<wp:posOffset>${e(from + x + by.x)}</wp:posOffset>`}</wp:positionH><wp:positionV relativeFrom="${start ? 'paragraph' : 'line'}"><wp:posOffset>${e(y + by.y)}</wp:posOffset></wp:positionV><wp:extent ${size}/><wp:effectExtent l="0" t="0" r="0" b="0"/>${lines ? '<wp:wrapTopAndBottom/>' : around}`;
  }

  /** A text box (onpage.ts reads it back), in the paragraph it goes with. `width`: of its column. */
  private textBox(it: { table: TablePos; blocks: Block[] }, part: Part, width: number): string {
    const t = it.table, cell = t.cells[0], b = cell.border ?? {}, l = b.top ?? b.left ?? b.bottom ?? b.right, lw = l?.width ?? 0, e = (n: number) => Math.max(0, Math.round(n * 9525)), room = width - t.insetLeft - t.insetRight;
    const fixed = t.fixed?.width, W = fixed === undefined ? room : typeof fixed === 'number' ? fixed : Math.min(fixed.px ?? Infinity, (fixed.pct / 100) * width), inner = Math.max(1, W - cell.paddingLeft - cell.paddingRight);
    const saved = [this.list, this.follows] as const;
    // One of a run of boxes: Word keeps the whole text in the first.
    const run = this.runOf(t), goes = !!run && run.seq > 0;
    if (goes && it.blocks.some((b) => b.text.trim())) this.bump(say('export.linked-box-text'));
    const text = this.flow(it.blocks, part, cell, inner);
    [this.list, this.follows] = saved;
    const H = t.rowMin?.[0] ?? it.blocks.reduce((h, x) => h + (x.format?.lineHeight ?? 20) * Math.max(1, Math.ceil((x.text.length * (x.format?.base.fontSize ?? 16) * 0.5) / inner)), cell.paddingTop + cell.paddingBottom);
    const id = ++this.drawings, w = Math.max(1, W - lw), h = Math.max(1, H - lw), size = `cx="${e(w)}" cy="${e(h)}"`, color = l && colorOf(l.color), fill = colorOf(cell.background), at = { left: 0, right: 0, ...t.floatMargin }, ml = shareOf(at.left, room), mr = shareOf(at.right, room), left = t.float === 'left', lines = !t.both && ml + W + mr >= room - 1, [gl, gr] = this.textGaps(t, ml, W, mr, lines);
    const x = t.insetLeft + (left ? ml : room - mr - W) + lw / 2, y = t.marginBefore + lw / 2;
    const open = t.place ? onPageXml(t.place, size, id, lw / 2, lw / 2)
      : `<wp:anchor distT="${e(t.marginBefore - (t.shapeTop ?? 0))}" distB="${e(t.marginAfter)}" distL="${e(gl)}" distR="${e(gr)}" simplePos="0" relativeHeight="${251658240 + id}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>${Math.round(x * 9525)}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>${Math.round(y * 9525)}</wp:posOffset></wp:positionV><wp:extent ${size}/><wp:effectExtent l="0" t="0" r="0" b="0"/>${lines ? '<wp:wrapTopAndBottom/>' : `<wp:wrapSquare wrapText="${t.both ? 'bothSides' : left ? 'right' : 'left'}"/>`}`;
    const ln = color ? `<a:ln w="${e(lw)}"><a:solidFill><a:srgbClr val="${plainHex(color)}"/></a:solidFill>${l!.style === 'dotted' || l!.style === 'dashed' ? `<a:prstDash val="${l!.style === 'dotted' ? 'sysDot' : 'dash'}"/>` : ''}</a:ln>` : '<a:ln><a:noFill/></a:ln>', in1 = (p: number) => e(p - lw / 2);
    const drawing = `<w:drawing>${open}<wp:docPr id="${id}" name="Text Box ${id}"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr${goes ? '' : ' txBox="1"'}/><wps:spPr><a:xfrm${t.rotate ? ` rot="${Math.round(t.rotate * 60000)}"` : ''}><a:off x="0" y="0"/><a:ext ${size}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fill ? `<a:solidFill><a:srgbClr val="${plainHex(fill)}"/></a:solidFill>` : '<a:noFill/>'}${ln}</wps:spPr>${goes ? `<wps:linkedTxbx id="${run!.id}" seq="${run!.seq}"/>` : `<wps:txbx${run ? ` id="${run.id}"` : ''}><w:txbxContent>${text}</w:txbxContent></wps:txbx>`}<wps:bodyPr rot="0" vert="horz" wrap="square" lIns="${in1(cell.paddingLeft)}" tIns="${in1(cell.paddingTop)}" rIns="${in1(cell.paddingRight)}" bIns="${in1(cell.paddingBottom)}" anchor="${cell.align === 'middle' ? 'ctr' : cell.align === 'bottom' ? 'b' : 't'}">${t.clip ? '<a:noAutofit/>' : '<a:spAutoFit/>'}</wps:bodyPr></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing>`;
    // As Word writes one: beside it the box of older Words. A reader that knows neither loses the words, and some the paragraph with them.
    const old = goes ? '' : `<w:pict><v:rect id="Text Box ${id}" style="width:${+(w * 0.75).toFixed(2)}pt;height:${+(h * 0.75).toFixed(2)}pt" ${fill ? `fillcolor="#${plainHex(fill)}"` : 'filled="f"'} ${color ? `strokecolor="#${plainHex(color)}" strokeweight="${+(lw * 0.75).toFixed(2)}pt"` : 'stroked="f"'}><v:textbox><w:txbxContent>${text.replace(/<w:bookmark(?:Start|End) [^>]*\/>|<w:drawing>[\s\S]*?<\/w:drawing>/g, '')}</w:txbxContent></v:textbox></v:rect></w:pict>`;
    return `<w:r><mc:AlternateContent><mc:Choice Requires="wps">${drawing}</mc:Choice><mc:Fallback>${old}</mc:Fallback></mc:AlternateContent></w:r>`;
  }
  private runs?: Map<string, { id: number; all: TablePos[] }>;
  private runOf(t: TablePos): { id: number; seq: number } | undefined {
    if (!t.flow) return undefined;
    if (!this.runs) {
      this.runs = new Map();
      for (const b of this.doc.blocks) { const x = b.cell?.table; if (!x?.flow || !x.place) continue; const r = this.runs.get(x.flow) ?? { id: this.runs.size + 1, all: [] }; this.runs.set(x.flow, r); if (!r.all.includes(x)) r.all.push(x); }
    }
    const r = this.runs.get(t.flow)!;
    return r.all.length > 1 ? { id: r.id, seq: r.all.indexOf(t) } : undefined;
  }
  /** The text boxes of an item, in runs. */
  private leads(it: Item, part: Part, width: number): string { return (it.lead ?? []).map((x) => this.textBox(x, part, width)).join(''); }

  /** How far the text stands from what floats, at its left and at its right, px. */
  private textGaps(t: TablePos, ml: number, whole: number, mr: number, lines = false): [number, number] {
    const all = ml + whole + mr, near = { left: 0, right: 0, ...t.shapeSides };
    return lines ? [0, 0] : t.both ? [ml - shareOf(near.left, all), mr - shareOf(near.right, all)] : t.float === 'left' ? [0, mr] : [ml, 0];
  }

  /** The frame (w:framePr) of the paragraphs in a box that floats, or the place of a table that does (w:tblpPr). `next`: what stands beside it. */
  private placed(t: TablePos, width: number, whole: number, next?: Block): string {
    const m = { left: 0, right: 0, ...t.floatMargin }, room = width - t.insetLeft - t.insetRight, left = t.float === 'left', ml = shareOf(m.left, room), mr = shareOf(m.right, room), w = (px: number) => Math.max(0, tw(px));
    const top = t.marginBefore, over = Math.max(0, top - (t.shapeTop ?? 0));
    if (t.frame) {
      const only = this.doc.blocks.filter((b) => b.cell?.table === t), kind = !t.fixed && next && !next.cell && openingOf(only, next), letter = !!kind;
      if (kind === 'word') this.lacks('opening-word');
      if (t.openTop) this.lacks('opening-align');
      const gap = Math.max(...this.textGaps(t, ml, whole, mr)), line = next?.format?.lineHeight ?? 0;
      if (letter && line) return `<w:framePr w:dropCap="drop" w:lines="${Math.max(2, Math.min(10, Math.round((only[0].format!.lineHeight || line) / line)))}"${gap > 0.5 ? ` w:hSpace="${w(gap)}"` : ''} w:wrap="around" w:vAnchor="text" w:hAnchor="text"/>`;
      return `<w:framePr${t.fixed ? ` w:w="${w(whole)}"` : ''}${gap > 0.5 ? ` w:hSpace="${w(gap)}"` : ''}${over > 0.5 || t.marginAfter > 0.5 ? ` w:vSpace="${w(Math.max(over, t.marginAfter))}"` : ''} w:wrap="around" w:vAnchor="text" w:hAnchor="text"${t.fixed || left ? ` w:x="${tw(t.insetLeft + (left ? ml : room - mr - whole)) || 1}"` : ' w:xAlign="right"'} w:y="${tw(top) || 1}"/>`;
    }
    const [gl, gr] = this.textGaps(t, ml, whole, mr);
    return `<w:tblpPr w:leftFromText="${w(gl)}" w:rightFromText="${w(gr)}" w:topFromText="${w(over)}" w:bottomFromText="${w(t.marginAfter)}" w:vertAnchor="text" w:horzAnchor="text" w:tblpX="${tw(t.insetLeft + (left ? ml : room - mr - whole) + (this.older && t.dir === 'ltr' && t.cells[0] ? this.padOf(t.cells[0], 'left') : 0)) || 1}" w:tblpY="${tw(top) || 1}"/>`;
  }

  // ---- Paragraphs, lists and tables -------------------------------------------------------

  /** The number and level of an item, and where the level puts its text. */
  private numbering(b: Block, c: Computed, start: number, end: number): { xml: string; ind?: string } | null {
    const counted = this.counted.of(b);
    if (counted) return { xml: counted };
    const l = listOf(this.doc, b), marker = b.format!.marker, first = c.textIndent;
    // An item with no number is one in Word too.
    if (!marker && elementOf(b)?.tag === 'li') return { xml: this.counted.bare(this.depth(b).depth) };
    if (!l || !marker) return null;
    const at0 = this.depth(b), depth = at0.depth;
    let key = at0.key;
    if (!key) key = this.follows && this.list ? this.list.key : b;
    const ordered = l.tag === 'ol' && /[\p{L}\p{N}]/u.test(marker), said = b.format!.counters?.parts, f = b.format!, letters = c.listStyleType === 'disc' || c.listStyleType === 'none' ? l.type : c.listStyleType, type = (letters in FMT ? letters : 'decimal') as CounterStyle, own = ordered ? said?.flatMap((p) => ('counter' in p ? [p.style] : []))[0] ?? type : type;
    // What is around the number, when the file says it.
    const text = said ? partsOf(b).map((p) => ('text' in p ? p.text : `%${depth + 1}`)).join('') : ordered ? `%${depth + 1}.` : marker, look = markerLook(b, (chain) => this.font(chain, []));
    const kind = JSON.stringify([ordered ? own : '', text, look, f.markerInside]);
    const at = this.list?.key === key ? this.list : null, has = at?.levels.get(depth);
    let n = 0;
    if (ordered) {
      const sign = marker.replace(/\.\s*$/, '').trim(), next = (has?.n ?? 0) + 1;
      n = said ? f.counters!.item ?? next : formatCounter(next, type, this.page.cleanNumbers) === sign ? next : 0;
      for (let k = 1; !n && k < 3000; k++) if (formatCounter(k, type, this.page.cleanNumbers) === sign) n = k;
      n ||= next;
    }
    if (!at || (has && (has.kind !== kind || (ordered && n !== has.n + 1)))) {
      this.list = { key, ...this.lists.add(), levels: new Map() };
    }
    const list = this.list!, level = list.levels.get(depth) ?? { kind, n: 0, start, end };
    if (!list.levels.has(depth)) {
      const hang = Math.max(0, Math.min(start, 24));
      this.lists.abstracts[list.abstract].set(depth, levelXml({
        level: depth, start: ordered ? n : 1, fmt: ordered ? FMT[own] : 'bullet', text, tail: f.markerInside ? f.markerTail ?? ' ' : '\t', look,
        ind: f.markerInside ? '' : `<w:pPr><w:ind w:left="${tw(start)}" w:hanging="${tw(hang)}"/></w:pPr>`,
      }));
      list.levels.set(depth, level);
    }
    level.n = n;
    // What is deeper counts anew after it.
    for (const k of [...list.levels.keys()]) if (k > depth) list.levels.get(k)!.n = 0;
    const xml = `<w:numPr><w:ilvl w:val="${depth}"/><w:numId w:val="${list.num}"/></w:numPr>`;
    // A number in its line stands where the paragraph's own indent puts it.
    if (f.markerInside) return { xml };
    return { xml, ind: Math.abs(level.start - start) < 0.5 && Math.abs(end) < 0.5 && first <= 0 ? '' : indent({ start, end }, first > 0 ? first : -Math.max(0, Math.min(start, 24))) };
  }
  private follows = false;
  /** How deep in lists a paragraph is, and the outermost one. */
  private depth(b: Block): { depth: number; key: unknown } {
    let depth = 0, key: unknown = null;
    if (!b.list) for (let n = b.source?.node as HtmlNode | null | undefined; n && !/^(td|th|aside|body)$/.test(n.tagName ?? '') && !isEndnote(n); n = parentOf(n)) if (/^[ou]l$/.test(n.tagName ?? '')) { depth++; key = n; }
    return { depth: Math.min(8, Math.max(0, depth - 1)), key };
  }

  /** What is around a paragraph that Word has for itself: the cell's room, and the columns'. */
  private around(b: Block, cols: MultiCol | undefined) {
    const c = b.cell, [l, r] = c?.turn === 90 ? [c.paddingTop, c.paddingBottom] : c?.turn ? [c.paddingBottom, c.paddingTop] : [c?.paddingLeft ?? 0, c?.paddingRight ?? 0];
    return { left: l + (cols?.insetLeft ?? 0), right: r + (cols?.insetRight ?? 0) };
  }

  private paragraph(b: Block, part: Part, cols: MultiCol | undefined, width: number, prevAfter: number, opts: { below?: number; sect?: string; noBreak?: boolean; /** The first of a section on a page of its own. */ opens?: boolean; frame?: string; cell?: CellPos; lead?: string; note?: { kind: string; sign: string; auto: boolean; area?: string } }): { xml: string; after: number } {
    const c = blockLook(this.doc, b)!, f = b.format!, s = this.styleOf(b), st = this.paraStyles.get(s) ?? this.paraStyles.get(undefined) ?? { p: {}, r: {} };
    const rtl = b.dir === 'rtl', out = this.around(b, cols), left = f.insetLeft - out.left, right = f.insetRight - out.right, start = rtl ? right : left, end = rtl ? left : right;
    // Word leaves the larger of what is after one paragraph and before the next, as CSS does; space of an element around them goes to the lower one.
    let before = c.marginTop;
    const after = Math.max(c.marginBottom, opts.below ?? 0);
    if (f.marginBefore > Math.max(prevAfter, before) + 0.5) before = f.breakBefore ? f.marginBeforeOwn ?? f.marginBefore : f.marginBefore;
    // At the head of a page the writer broke to, Word takes from this what it left after the paragraph before (convert.ts).
    if ((f.breakBefore || opts.opens) && before > 0) before += prevAfter;
    const props = paraProps({ ...c, direction: b.dir }, { start, end, before, after, tall: b.runs?.some((r) => r.image && !r.image.place && !r.image.float), font: this.tallAs(b), east: this.grid > 0 && (!b.cell || this.older) && !!b.format?.lineStep && east(b), han: this.han }), p = over(props, st.p);
    // Word's cells stand on no grid of themselves.
    if (b.cell && !f.lineStep && !(this.older && this.gridInCells)) delete p.snapToGrid;
    const id = s && this.styleIds.get(s);
    if (id && id !== 'Normal') p.pStyle = `<w:pStyle w:val="${id}"/>`;
    const num = this.numbering(b, c, start, end);
    if (num) { p.numPr = num.xml; if (num.ind) p.ind = num.ind; else if (num.ind === '') { delete p.ind; if (/w:right="(?!0")/.test(st.p?.ind ?? '')) p.ind = '<w:ind w:right="0"/>'; } } // what a style leaves on the other side is not the level's
    else if (!f.marker && b.source && !this.inList(b)) this.list = null;
    if (f.breakBefore && !opts.noBreak) p.pageBreakBefore = '<w:pageBreakBefore/>';
    if (/^h[1-6]$/.test(b.type) && +b.type[1] !== (s && this.levelOf(s))) p.outlineLvl = `<w:outlineLvl w:val="${+b.type[1] - 1}"/>`;
    const { shd: _, ...mark } = over(runProps({ ...f.base, backgroundColor: undefined }, this.font(f.base.fontFamily, [], b)), st.r);
    p.rPr = rPr({ ...mark, ...(rtl ? { rtl: '<w:rtl/>' } : {}), ...(f.hidden ? { vanish: '<w:vanish/>' } : {}) });
    if (b.end) p.rPr = `<w:rPr><w:${b.end.kind}${this.by(b.end.author, b.end.time)}/>${p.rPr.replace(/^<w:rPr>/, '').replace(/<\/w:rPr>$/, '')}</w:rPr>`;
    if (f.keepWithNext && !b.cell) p.keepNext = '<w:keepNext/>';
    const mid = f.centerLast ? this.middle(b, props, Math.max(1, width - left - right), start) : undefined;
    if (f.centerLast) this.lacks('last-center');
    if (mid && !mid.tab) p.jc = '<w:jc w:val="center"/>'; else if (mid) p.tabs = `<w:tabs><w:tab w:val="center" w:pos="${mid.tab}"/></w:tabs>`;
    this.gapsOf(b, c);
    if (opts.sect) p.sectPr = opts.sect;
    const own = elementOf(b), told = wasOf(own);
    if (told) {
      // The same of the element it was; its place in a list is not in the change.
      const el = formerElement(own!), was = lookAs(this.doc, b, el)!, old = this.styleOf(b, el), of = this.paraStyles.get(old) ?? this.paraStyles.get(undefined) ?? { p: {}, r: {} };
      const side = (x: Computed, k: 'Left' | 'Right') => x[`margin${k}`] + x[`padding${k}`] + x[`border${k}`].width, moved = (k: 'Left' | 'Right') => side(was, k) - side(c, k);
      const q = over(paraProps(was, {
        start: start + moved(rtl ? 'Right' : 'Left'), end: end + moved(rtl ? 'Left' : 'Right'), before: was.marginTop === c.marginTop ? before : was.marginTop, after: was.marginBottom === c.marginBottom ? after : was.marginBottom,
        tall: b.runs?.some((r) => r.image && !r.image.place && !r.image.float), font: this.tallAs(b), han: this.han,
      }), of.p), style = old && this.styleIds.get(old);
      if (style && style !== 'Normal') q.pStyle = `<w:pStyle w:val="${style}"/>`;
      if (num) { q.numPr = num.xml; if (p.ind) q.ind ??= p.ind; }
      if (/^h[1-6]$/.test(el.tag) && +el.tag[1] !== (old && this.levelOf(old))) q.outlineLvl = `<w:outlineLvl w:val="${+el.tag[1] - 1}"/>`;
      p.pPrChange = `<w:pPrChange${this.by(told.author, told.time)}>${pPr(q) || '<w:pPr/>'}</w:pPrChange>`;
    }
    if (opts.frame) {
      p.framePr = opts.frame;
      // The border and the ground of the box are its paragraphs'.
      const box = opts.cell!, fill = colorOf(box.background), k = box.border ?? {}, pad = { top: box.paddingTop, bottom: box.paddingBottom, left: box.paddingLeft, right: box.paddingRight };
      if (fill && !p.shd) p.shd = `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`;
      if (Object.keys(k).length && !p.pBdr) p.pBdr = `<w:pBdr>${(['top', 'left', 'bottom', 'right'] as const).map((s) => (k[s] ? line(s, k[s]!.width === 1 ? 2 / 3 : k[s]!.width, k[s]!.color, Math.max(0, pad[s] - k[s]!.width), k[s]!.style) : '')).join('')}</w:pBdr>`;
    }
    let lead = f.columnBreak && cols ? '<w:r><w:br w:type="column"/></w:r>' : '', skip = 0;
    if (opts.note && b.text.trimStart().startsWith(opts.note.sign) && opts.note.sign) {
      const at = b.text.indexOf(opts.note.sign), r = b.runs?.find((x) => x.end > at);
      skip = at + opts.note.sign.length;
      const pr = r ? this.runXml(b, r.style, st.r, rtl) : '';
      lead += `<w:r>${pr}${opts.note.auto ? `<w:${opts.note.kind}Ref/>` : this.words(opts.note.sign)}</w:r>`;
    }
    if (opts.note?.area) {
      // Word has notes of one kind: which this is, is said at its head.
      const pr = this.runXml(b, b.format?.base ?? b.runs![0].style, st.r, rtl), says = this.areaTitle(opts.note.area);
      lead += `<w:r>${pr}<w:t xml:space="preserve"> </w:t></w:r><w:r>${pr}${this.words(`${says}:`)}</w:r>`;
    }
    return { xml: `<w:p${paraId(b.blockId)}>${pPr(p)}${opts.lead ?? ''}${lead}${this.inline(b, part, st.r, Math.max(1, width - left - right), skip, left, mid)}${b.end?.space ? '<w:r><w:t xml:space="preserve"> </w:t></w:r>' : ''}</w:p>`, after };
  }
  /** Where its lines in the middle go on a tab; no tab: all its lines are such, and it is centred. Undefined where the layout did not say, or its own tabs are in the way. */
  private middle(b: Block, props: Props, room: number, start: number): Middle | undefined {
    const said = b.blockId === undefined ? undefined : this.o.last?.get(b.blockId), jc = / w:val="(\w+)"/.exec(props.jc ?? '')?.[1] ?? 'left';
    if (!said || said.length !== b.text.length || !said.at.length) return undefined;
    if (said.at.every((x) => !x || b.text[x - 1] === '\n') && said.at[0] === 0 && said.at.length === (b.text.replace(/\n$/, '').match(/\n/g)?.length ?? 0) + 1) return { at: [0], tab: 0, jc };
    return b.format!.tabStops?.length || b.text.includes('\t') ? undefined : { at: said.at, tab: tw(start + room / 2), jc };
  }

  /** What a paragraph says of itself that Word says otherwise, or not at all. */
  private gapsOf(b: Block, c: Computed) {
    const f = b.format!;
    if (f.fillLast && f.align === 'justify' && !f.letterFill) this.lacks('last-filled');
    if (f.opening) this.lacks('hung-line');
    if (f.spaceMax && f.align === 'justify' && !f.letterFill) this.lacks('space-limits');
    if (f.lastMin) this.lacks('last-line');
    if (f.wideLetters && f.align === 'justify') this.lacks('wide-letters');
    if (c.orphans > 2 || c.widows > 2) this.lacks('orphans');
    if (c.marginTop < -0.5 || c.marginBottom < -0.5) this.lacks('negative-space');
    const frame = f.box?.border, pad = [c.paddingTop, c.paddingBottom], far = 31 * PX_PER_PT + 0.5;
    if (!b.cell && (pad.some((x) => x > far) || (!frame?.top && c.paddingTop > 0.5) || (!frame?.bottom && c.paddingBottom > 0.5))) this.lacks('padding');
    if (seeThrough(c.backgroundColor)) this.lacks('see-through');
    if (f.hyphens === 'auto' && JSON.stringify(f.hyphenLimit ?? null) !== JSON.stringify(this.limit ?? null)) this.lacks('hyphen-limits');
    for (const r of b.runs ?? []) {
      const s = r.style;
      if (s.fontWeight !== 400 && s.fontWeight !== 700) this.lacks('weights');
      if (s.textDecoration !== 'none') { const l = linesOf(s.textDecoration).find((x) => x.line === 'line-through'); if (l && (l.color || (l.style && l.style !== 'solid' && l.style !== 'double'))) this.lacks('strike'); }
      if (s.shadow) { const all = shadowsOf(s.shadow), glows = all.filter((x) => !x.x && !x.y && x.blur).length; if (glows > 1 || all.length - glows > 1) this.lacks('shadows'); }
      if (s.backgroundColor && seeThrough(s.backgroundColor)) this.lacks('see-through');
      if (dateOf(s)?.auto) this.lacks('today');
    }
  }
  private limit: NonNullable<Block['format']>['hyphenLimit'];
  private han = false;
  private inList(b: Block) {
    for (let n = b.source?.node as HtmlNode | null | undefined; n && !/^(td|th|aside|body)$/.test(n.tagName ?? '') && !isEndnote(n); n = parentOf(n)) if (/^[ou]l$/.test(n.tagName ?? '')) return b.list !== null;
    return false;
  }

  /** The paragraphs and tables straight inside a cell, or outside any. */
  private items(blocks: Block[], cell: CellPos | undefined): Item[] {
    const out: Item[] = [];
    for (const b of blocks) {
      let c = b.cell;
      if (c === cell) { out.push({ block: b }); continue; }
      while (c && c.table.parent !== cell) c = c.table.parent;
      if (!c) { out.push({ block: b }); continue; }
      const last = out[out.length - 1];
      if (last && 'table' in last && last.table === c.table) last.blocks.push(b); else out.push({ table: c.table, blocks: [b] });
    }
    // The text boxes go into the paragraph after them; with none, into the one before.
    const after = (i: number): Item | undefined => { let k = i + 1; while (out[k] && 'table' in out[k] && (out[k] as { table: TablePos }).table.frame) k++; return out[k]; };
    const boxed = (it: Item, next: Item | undefined): it is { table: TablePos; blocks: Block[] } => 'table' in it && (!!it.table.place || (!!it.table.frame && !!it.table.float && !!(it.table.rowMin || it.table.cells[0].align !== 'top') && !!next && 'block' in next));
    if (!out.some((it, i) => boxed(it, after(i)))) return out;
    const rest: Item[] = [];
    let wait: { table: TablePos; blocks: Block[] }[] = [];
    out.forEach((it, i) => { if (boxed(it, after(i))) { wait.push(it); return; } rest.push(wait.length ? { ...it, lead: wait } : it); wait = []; });
    if (wait.length) { const at = rest[rest.length - 1]; if (at) at.lead = [...(at.lead ?? []), ...wait]; else rest.push({ block: { ...wait[0].blocks[0], text: '', runs: undefined, anchors: undefined, cell } as Block, lead: wait }); }
    return rest;
  }

  /** What is in a cell or a note: Word wants a paragraph at its end. */
  private flow(blocks: Block[], part: Part, cell: CellPos | undefined, width: number, note?: { kind: string; sign: string; auto: boolean; area?: string }): string {
    const items = this.items(blocks, cell), out: string[] = [];
    let after = 0;
    items.forEach((it, i) => {
      if ('table' in it) { if (i && 'table' in items[i - 1]) out.push(thin()); if (it.lead) out.push(thin().replace('</w:p>', `${this.leads(it, part, width)}</w:p>`)); out.push(this.table(it, part, width)); after = 0; this.follows = false; return; }
      const p = this.paragraph(it.block, part, undefined, width, after, { below: below(items[i + 1]), noBreak: !!cell, lead: this.leads(it, part, width), note: i === 0 ? note : undefined });
      this.follows = !!it.block.format?.marker;
      out.push(p.xml); after = p.after;
    });
    if (!items.length) out.push('<w:p/>'); else if ('table' in items[items.length - 1]) out.push(thin());
    return out.join('');
  }

  /** The table as it was, by its place among the document's. */
  private former: { now: TablePos[]; was: TablePos[] } | undefined;
  private tableBefore(t: TablePos): TablePos | undefined {
    const f = (this.former ??= { now: tablesOf(this.doc.blocks), was: formerTables(this.doc) }), x = f.now.length === f.was.length ? f.was[f.now.indexOf(t)] : undefined;
    return x && x.rows === t.rows && x.cols === t.cols && x.cells.length === t.cells.length ? x : undefined;
  }
  /** How wide a table is, as it is laid out: its percentage is of what holds it, with its own margins (fixedWidths). */
  private wholeOf(t: TablePos, width: number): number {
    const room = Math.max(1, width - t.insetLeft - t.insetRight), f = t.fixed;
    return !f ? room : typeof f.width === 'number' ? f.width : Math.min(f.width.px ?? Infinity, (f.width.pct / 100) * Math.max(1, width - t.insetLeft - t.insetRight + f.margins));
  }
  /** The padding of a cell at a side: what it holds there is that and its border. */
  private padOf(c: CellPos, side: 'left' | 'right'): number { return Math.max(0, (side === 'left' ? c.paddingLeft : c.paddingRight) - (c.border?.[side]?.width ?? 0)); }
  /** Does a table that is not measured from the left go out of the text there? */
  private outLeft(t: TablePos, width: number): boolean {
    if (t.float || t.frame) return false;
    const whole = this.wholeOf(t, width), l = !!t.autoLeft, r = !!t.autoRight, end = width - t.insetRight - whole;
    const x = l && r ? t.insetLeft + Math.max(0, width - t.insetLeft - t.insetRight - whole) / 2 : l ? end : r || t.placeDir === 'ltr' ? t.insetLeft : end;
    return x < -0.5 && (t.dir === 'rtl' || l || (!r && Math.abs(t.insetLeft - t.insetRight) < 1));
  }
  /** What Word says of a table, its rows and its cells. */
  private tableProps(t: TablePos, width: number, sides: { left: number; right: number }) {
    const rtl = t.dir === 'rtl', fixed = t.fixed, room = Math.max(1, width - t.insetLeft - t.insetRight);
    const whole = this.wholeOf(t, width);
    let cols = Array.from({ length: t.cols }, (_x, k) => { const c = fixed?.cols[k]; return c === null || c === undefined ? 0 : typeof c === 'number' ? c : (c.pct / 100) * whole; });
    const said = cols.reduce((a, x) => a + x, 0), open = cols.filter((x) => !x).length;
    if (open) cols = cols.map((x) => x || Math.max(8, (whole - said) / open));
    const sum = (from: number, n: number) => cols.slice(from, from + n).reduce((a, x) => a + x, 0);
    // Word measures from the table's own start. With no side open, it stands at the start of what it is in (CSS 2.1 §10.3.3).
    const own = t.dir === 'rtl', [start, end] = own ? [t.insetRight - sides.right, t.insetLeft - sides.left] : [t.insetLeft - sides.left, t.insetRight - sides.right], sideAuto = !!(own ? t.autoRight : t.autoLeft), otherAuto = !!(own ? t.autoLeft : t.autoRight);
    // Out into both margins by the same: in the middle, and wider than the text.
    // In the middle of a room that is not as far in at both sides, it is so far from the start.
    const even = Math.abs(start - end) < 1, both = sideAuto && otherAuto, jc = (both || (!sideAuto && !otherAuto && start < -0.5)) && even ? 'center' : (sideAuto || otherAuto ? sideAuto && !both : t.dir !== t.placeDir) ? 'right' : undefined;
    // An older Word lets the padding of the first cell out, and measures to the text in it: also from the end, where a table is then said by how far in it starts.
    const first = t.cells[0], pad = this.older && first ? this.padOf(first, own ? 'right' : 'left') : 0, far = jc === 'right' && pad > 0.5 && !!fixed;
    const ind = (both ? start + Math.max(0, width - t.insetLeft - t.insetRight - whole) / 2 : far ? width - (own ? t.insetLeft : t.insetRight) - whole : start) + pad;
    const tblW = !fixed ? '<w:tblW w:w="0" w:type="auto"/>' : typeof fixed.width !== 'number' && fixed.width.px === undefined && Math.abs(start + end - fixed.margins) < 1 && start > -0.5 && end > -0.5 && !this.older ? `<w:tblW w:w="${Math.round(fixed.width.pct * 50)}" w:type="pct"/>` : `<w:tblW w:w="${tw(whole)}" w:type="dxa"/>`;
    if (t.fit) this.lacks('table-fit');
    if (Math.abs(t.spacing[0] - t.spacing[1]) > 0.5) this.lacks('cell-spacing');
    const as = tableStyleOf(this.doc, t);
    const pr = `${as.className ? `<w:tblStyle w:val="${this.tableStyleId(as.className)}"/>` : ''}${t.float ? this.placed(t, width, whole) : ''}${rtl ? '<w:bidiVisual/>' : ''}${tblW}${jc && !far && !t.float ? `<w:jc w:val="${jc}"/>` : ''}${t.spacing[0] > 0 ? `<w:tblCellSpacing w:w="${Math.round(tw(t.spacing[0]) / 2)}" w:type="dxa"/>` : ''}${(Math.abs(ind) > 0.5 || this.older) && (!jc || far) && !t.float ? `<w:tblInd w:w="${tw(ind)}" w:type="dxa"/>` : ''}<w:tblLayout w:type="${fixed ? 'fixed' : 'autofit'}"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>${as.className ? tableLookXml(as.parts, t.headRows > 0 || !!as.head) : ''}`, columns = `${cols.map((c) => `<w:gridCol w:w="${tw(c)}"/>`).join('')}`;
    const grid: (CellPos | undefined)[][] = Array.from({ length: t.rows }, () => []);
    for (const c of t.cells) for (let r = c.row; r < Math.min(t.rows, c.row + c.rowSpan); r++) for (let k = c.col; k < c.col + c.colSpan; k++) grid[r][k] = c;
    /** Is there a line at this side of the cell, in the cell next to it? */
    const facing = (c: CellPos, side: 'top' | 'left' | 'bottom' | 'right') => {
      // Word names the sides of a right-to-left table from its start: left is where the row begins.
      const row = side === 'top' ? c.row - 1 : side === 'bottom' ? c.row + c.rowSpan : c.row, at = side === 'left' ? c.col - 1 : side === 'right' ? c.col + c.colSpan : c.col;
      return !!grid[row]?.[at]?.border?.[side === 'top' ? 'bottom' : side === 'bottom' ? 'top' : side === 'left' ? (rtl ? 'left' : 'right') : rtl ? 'right' : 'left'];
    };
    return {
      table: t, pr, columns, grid,
      wide: (c: CellPos) => sum(c.col, c.colSpan),
      gap: (k: number) => tcW(fixed ? cols[k] : 0),
      row: (r: number, short: number) => {
        const min = t.rowMin?.[r];
        // A row stands whole on a page unless it says it does not, and in Word the other way.
        return `${t.rowCut?.[r] ? '' : '<w:cantSplit/>'}${short ? `<w:gridAfter w:val="${short}"/>` : ''}${min ? `<w:trHeight w:val="${tw(min)}" w:hRule="atLeast"/>` : ''}${r < t.headRows ? '<w:tblHeader/>' : ''}`;
      },
      cell: (c: CellPos, r: number) => {
        const at = (n: number) => sum(c.col, n), b = c.border ?? {}, [s, e] = rtl ? ['right', 'left'] as const : ['left', 'right'] as const;
        if (r === c.row && c.align === 'baseline') this.lacks('cell-baseline');
        if (r === c.row && c.background && seeThrough(c.background)) this.lacks('see-through');
        const lines = ([['top', b.top], ['left', b[s]], ['bottom', b.bottom], ['right', b[e]]] as const).map(([side, x]) => (x ? line(side, x.width === 1 ? 2 / 3 : x.width, x.color, 0, x.style) : as.className && !facing(c, side) ? `<w:${side} w:val="nil"/>` : '')).join('');
        const room = (v: number, x: { width: number } | undefined) => Math.max(0, tw(v - (x?.width ?? 0)));
        const pads = `<w:tcMar><w:top w:w="${room(c.paddingTop, b.top)}" w:type="dxa"/><w:left w:w="${room(rtl ? c.paddingRight : c.paddingLeft, b[s])}" w:type="dxa"/><w:bottom w:w="${room(c.paddingBottom, b.bottom)}" w:type="dxa"/><w:right w:w="${room(rtl ? c.paddingLeft : c.paddingRight, b[e])}" w:type="dxa"/></w:tcMar>`;
        const fill = colorOf(c.background), merge = c.rowSpan > 1 ? (r === c.row ? '<w:vMerge w:val="restart"/>' : '<w:vMerge/>') : '';
        const v = c.align === 'middle' ? '<w:vAlign w:val="center"/>' : c.align === 'bottom' ? '<w:vAlign w:val="bottom"/>' : '';
        const way = c.turn ? `<w:textDirection w:val="${c.turn === 90 ? 'tbRl' : 'btLr'}"/>` : '';
        return `${tcW(fixed ? at(c.colSpan) : 0)}${c.colSpan > 1 ? `<w:gridSpan w:val="${c.colSpan}"/>` : ''}${merge}${lines ? `<w:tcBorders>${lines}</w:tcBorders>` : ''}${fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>` : ''}${pads}${way}${v}`;
      },
    };
  }

  /** `within`: the columns it is in, whose sides its insets hold; `width` holds them too. */
  private table(it: { table: TablePos; blocks: Block[] }, part: Part, width: number, within?: MultiCol, next?: Block): string {
    const t = it.table, cell = t.parent, sides = cell && !cell.turn ? { left: cell.paddingLeft, right: cell.paddingRight } : { left: within?.insetLeft ?? 0, right: within?.insetRight ?? 0 };
    const rtl = t.dir === 'rtl', fixed = t.fixed, room = Math.max(1, width - t.insetLeft - t.insetRight);
    const whole = this.wholeOf(t, width);
    let cols = Array.from({ length: t.cols }, (_x, k) => { const c = fixed?.cols[k]; return c === null || c === undefined ? 0 : typeof c === 'number' ? c : (c.pct / 100) * whole; });
    if (it.table.frame) {
      // A box of paragraphs: they are in a frame.
      const cell = t.cells[0], frame = this.placed(t, width, whole, next);
      let after = 0;
      return this.items(it.blocks, cell).map((x) => {
        if ('table' in x) { this.lacks('table-in-box'); return this.table(x, part, width); }
        const p = this.paragraph(x.block, part, undefined, whole, after, { noBreak: true, frame, cell });
        after = p.after;
        return p.xml;
      }).join('');
    }
    const is = this.tableProps(t, width, sides), parts = t.reviewed ? tableParts(t) : undefined;
    // What the table was before its look changed.
    const before = parts && tableChanges(t).some((c) => c.of === 'table') ? this.tableBefore(t) : undefined, was = before && this.tableProps(before, width, sides);
    const told = parts && (wasOf(parts.wrap) ?? parts.cols.map(wasOf).find(Boolean));
    const out = [`<w:tbl><w:tblPr>${is.pr}${told && was ? `<w:tblPrChange${this.by(told.author, told.time)}><w:tblPr>${was.pr}</w:tblPr></w:tblPrChange>` : ''}</w:tblPr><w:tblGrid>${is.columns}${told && was && was.columns !== is.columns ? `<w:tblGridChange w:id="${++this.revision}"><w:tblGrid>${was.columns}</w:tblGrid></w:tblGridChange>` : ''}</w:tblGrid>`];
    const inside = new Map<CellPos, Block[]>();
    for (const b of it.blocks) { let c = b.cell; while (c && c.table !== t) c = c.table.parent; if (c) inside.set(c, [...(inside.get(c) ?? []), b]); }
    const { grid } = is;
    const rowIds = rowBlockIds(t);
    for (let r = 0; r < t.rows; r++) {
      out.push(`<w:tr${paraId(rowIds[r])}>`);
      let short = 0;
      while (short < t.cols && !grid[r][t.cols - 1 - short]) short++;
      const own = parts?.rows[r]?.wrap, mark = markOf(own), told = wasOf(own), trPr = is.row(r, short), had = told && was?.row(r, short);
      if (trPr || mark || had !== undefined) out.push(`<w:trPr>${trPr}${mark ? `<w:${mark.kind}${this.by(mark.author, mark.time)}/>` : ''}${had !== undefined ? `<w:trPrChange${this.by(told!.author, told!.time)}><w:trPr>${had}</w:trPr></w:trPrChange>` : ''}</w:trPr>`);
      for (let k = 0; k < t.cols - short;) {
        const c = grid[r][k];
        if (!c) { out.push(`<w:tc><w:tcPr>${is.gap(k)}</w:tcPr><w:p/></w:tc>`); k++; continue; }
        // A cell of rows that came or went says it in its rows; what changed in its look, once for all of it.
        const wrap = parts && r === c.row ? partOf(c).wrap : undefined, mark = parts && markOf(partOf(c).wrap), told = wasOf(wrap) ?? wasOf(parts?.wrap), tcPr = is.cell(c, r), old = told && was?.table.cells.find((x) => x.row === c.row && x.col === c.col), had = old && was!.cell(old, r);
        out.push(`<w:tc><w:tcPr>${tcPr}${mark ? `<w:cell${mark.kind === 'ins' ? 'Ins' : 'Del'}${this.by(mark.author, mark.time)}/>` : ''}${had !== undefined && had !== tcPr ? `<w:tcPrChange${this.by(told!.author, told!.time)}><w:tcPr>${had}</w:tcPr></w:tcPrChange>` : ''}</w:tcPr>`);
        out.push(r === c.row ? this.flow(inside.get(c) ?? [], part, c, Math.max(1, is.wide(c))) : '<w:p/>', '</w:tc>');
        k = c.col + c.colSpan;
      }
      out.push('</w:tr>');
    }
    out.push('</w:tbl>');
    return out.join('');
  }

  // ---- Pages and sections -----------------------------------------------------------------

  private heads = new Map<string, string>();
  /** What the running elements hold, their blocks named apart from the document's. */
  private running = new Map<string, Block[]>();
  /** The heads of the section before. */
  private refs = new Map<string, string>();
  private evenOdd = false;
  private mirrored = false;
  private targets = new Set<string>();
  private get odd(): 'left' | 'right' { return this.page.direction === 'rtl' ? 'left' : 'right'; }

  /** The field that shows the text of a style, for a named string. */
  private chapterSets?: Map<string, { level: number; after: string }>;
  /** The number of a heading as a named string (`string-set: x counter(...) "-"`): of which headings, and what stands after it. */
  private chapterOf(string: string): { level: number; after: string } | undefined {
    if (!this.chapterSets) {
      this.chapterSets = new Map();
      for (const b of this.doc.blocks) for (const s of b.format?.stringSet ?? []) {
        const level = +(/^h([1-6])$/.exec(b.type)?.[1] ?? 0), last = s.parts.at(-1);
        if (level && !this.chapterSets.has(s.name) && s.parts.some((p) => 'count' in p) && s.parts.every((p) => 'count' in p || 'text' in p)) this.chapterSets.set(s.name, { level, after: last && 'text' in last ? last.text : '' });
      }
    }
    return this.chapterSets.get(string);
  }

  /** The chapter's number the section says, while its heads are written. */
  private chapterNow?: { level: number; after: string };
  /** A run of a head that says the chapter's number, right before the page's. */
  private beforePage(runs: readonly Run[], i: number): { level: number; after: string } | undefined {
    const r = runs[i].ref, next = runs[i + 1]?.ref;
    return r?.what === 'string' && next?.what === 'here' ? this.chapterOf(r.target) : undefined;
  }
  private runningChapter(boxes: MarginBox[]): { level: number; after: string } | undefined {
    for (const b of boxes) for (const p of b.parts) if ('element' in p) for (const x of this.running.get(p.element) ?? []) for (let i = 0; i < (x.runs?.length ?? 0); i++) { const of = this.beforePage(x.runs!, i); if (of && CHAPTER[of.after]) return of; }
    return undefined;
  }

  private styleRef(string: string, which: string): string {
    const chapter = this.chapterOf(string);
    if (chapter) return `STYLEREF ${chapter.level} \\s${which === 'last' ? ' \\l' : ''}`;
    const s = this.styles.find((x) => x.kind === 'paragraph' && stringsOfStyle(x).includes(string));
    if (!s) { this.lacks('string-text'); return ''; }
    if (which === 'start' || which === 'first-except') this.lacks('string-from');
    return `STYLEREF "${this.wordName(s).replace(/"/g, '')}"${which === 'last' ? ' \\l' : ''}`;
  }

  private headXml(part: 'header' | 'footer', kind: PageKind, fmt: CounterStyle, room: number, width: number, chapter?: { level: number; after: string }): string {
    let boxes = MARGIN_BOXES.filter((n) => n.startsWith(part === 'header' ? 'top' : 'bottom')).map((n) => kind.boxes.find((b) => b.name === n)).filter((b): b is MarginBox => !!b && b.parts.length > 0), marks = '';
    const file = new Part();
    const spaced = (used: number) => { const more = Math.max(0, tw(room) - used); return `<w:spacing w:before="${part === 'footer' ? more : 0}" w:after="${part === 'header' ? more : 0}" w:line="240" w:lineRule="auto"/>`; };
    let xml = room ? `<w:p>${pPr({ spacing: spaced(230) })}</w:p>` : '<w:p/>';
    // A box that holds only what stands on the page (a watermark) goes with the line of the others.
    const mark = (b: MarginBox) => b.parts.every((p) => 'element' in p && this.running.get(p.element)?.some((x) => x.cell?.table.place) && this.running.get(p.element)!.every((x) => x.cell?.table.place || !x.text.trim()));
    if (boxes.length > 1 && !boxes.every(mark)) {
      for (const b of boxes.filter(mark)) for (const p of b.parts) if ('element' in p) marks += /<\/w:pPr>([\s\S]*)<\/w:p>\s*$/.exec(this.flow(this.running.get(p.element)!, file, undefined, Math.max(1, width - (kind.margin.left ?? 96) - (kind.margin.right ?? 96))))?.[1] ?? '';
      boxes = boxes.filter((b) => !mark(b));
    }
    const held = boxes.flatMap((b) => b.parts.flatMap((p) => ('element' in p && this.running.get(p.element)?.length ? [p.element] : [])))[0];
    if (held !== undefined) {
      // A head of paragraphs and tables: written as the document's own.
      const was = this.heads.get(`${part}|=${held}`);
      if (was) return was;
      if (boxes.length > 1) this.lacks('head-beside');
      this.follows = false;
      this.chapterNow = chapter;
      xml = this.flow(this.running.get(held)!, file, undefined, Math.max(1, width - (kind.margin.left ?? 96) - (kind.margin.right ?? 96)));
      this.chapterNow = undefined;
      this.follows = false;
    } else if (boxes.length) {
      const rtl = boxes[0].dir === 'rtl', across = tw(width - (kind.margin.left ?? 96) - (kind.margin.right ?? 96));
      const place = (b: MarginBox) => (b.name.endsWith('center') ? 1 : b.name.endsWith('right') === rtl ? 0 : 2);
      const run = (b: MarginBox, inner: string, dir: boolean) => `<w:r>${rPr({ ...runProps(b.style, this.font(b.style.fontFamily, [])), ...(dir ? { rtl: '<w:rtl/>' } : {}) })}${inner}</w:r>`;
      const field = (b: MarginBox, code: string) => run(b, '<w:fldChar w:fldCharType="begin"/>', false) + run(b, `<w:instrText xml:space="preserve"> ${esc(code)} </w:instrText>`, false) + run(b, '<w:fldChar w:fldCharType="separate"/>', false) + run(b, '<w:t>1</w:t>', false) + run(b, '<w:fldChar w:fldCharType="end"/>', false);
      const text = (b: MarginBox, p: ContentPart): string => {
        if ('text' in p) return byDirection(p.text, b.dir === 'rtl').map((d) => run(b, this.words(p.text.slice(d.start, d.end)), d.rtl)).join('');
        if ('counter' in p && p.counter === 'page' && p.style === 'pagehtml-daf') { this.lacks('daf'); return dafField('PAGE', formatCounter(1, 'pagehtml-daf'), (x) => run(b, x, false)); }
        if ('counter' in p) return field(b, `${p.counter === 'page' ? 'PAGE' : 'NUMPAGES'}${p.counter === 'page' && p.style === fmt ? '' : ` \\* ${SWITCH[p.style]}`}`);
        if ('word' in p) this.lacks('catchword');
        if (!('string' in p)) return '';
        const of = this.chapterOf(p.string), next = b.parts[b.parts.indexOf(p) + 1];
        // Before the page's number it is the section that says it (`chapStyle`).
        if (of && chapter && of.level === chapter.level && of.after === chapter.after && next && 'counter' in next && next.counter === 'page') return '';
        const code = this.styleRef(p.string, p.which);
        return code && field(b, code) + (of?.after ? run(b, this.words(of.after), false) : '');
      };
      const single = boxes.length === 1, order = [...boxes].sort((x, y) => place(x) - place(y));
      let at = 0;
      const inner = order.map((b) => { let tabs = ''; if (!single) while (at < place(b)) { tabs += '<w:r><w:tab/></w:r>'; at++; } return tabs + b.parts.map((p) => text(b, p)).join(''); }).join('');
      const p: Props = {
        spacing: spaced(Math.round(tw(Math.max(...boxes.map((b) => b.style.fontSize))) * singleLine(boxes[0].style.fontFamily[0]))), ...(rtl ? { bidi: '<w:bidi/>' } : { bidi: '<w:bidi w:val="0"/>' }), ind: indent({ start: 0, end: 0 }, 0),
        jc: `<w:jc w:val="${single && boxes[0].name.endsWith('center') ? 'center' : single && place(boxes[0]) === 2 ? 'right' : 'left'}"/>`,
        ...(single ? {} : { tabs: `<w:tabs><w:tab w:val="center" w:pos="${Math.round(across / 2)}"/><w:tab w:val="right" w:pos="${across}"/></w:tabs>` }),
      };
      xml = `<w:p>${pPr(p)}${marks}${inner}</w:p>`;
    }
    const key = held === undefined ? `${part}|${xml}` : `${part}|=${held}`, has = this.heads.get(key);
    if (has) return has;
    const name = `${part}${this.heads.size + 1}`, tag = part === 'header' ? 'hdr' : 'ftr';
    this.part(name, `<w:${tag} ${NS}>${xml}</w:${tag}>`, file, part);
    const id = this.main.rel(part, `${name}.xml`);
    this.heads.set(key, id);
    return id;
  }

  private sect(s: Section, first: boolean, prev: Section | undefined): string {
    const page = this.page, kinds = (s.name !== undefined && page.named[s.name]) || page.kinds, odd = kinds[this.odd], even = kinds[this.odd === 'left' ? 'right' : 'left'];
    // A section has one margin above and one below. A page with more of either has a taller head, which pushes the text.
    const open = this.odd === 'left' ? kinds.openLeft : kinds.openRight, first1 = first ? (this.title ? this.firstOf(kinds) : undefined) : prev?.name !== s.name && open && differs(open, odd) ? open : undefined, used = [odd, even, ...(first1 ? [first1] : [])];
    const least = (side: 'top' | 'bottom') => Math.min(...used.map((k) => k.margin[side] ?? 96));
    const top = least('top'), bottom = least('bottom');
    const from = (part: 'top' | 'bottom', edge: number) => { const b = used.flatMap((k) => k.boxes).find((x) => x.name.startsWith(part)); return b ? Math.max(0, b.valign === part ? b.pad?.[part] ?? 0 : (edge - b.lineHeight) / 2) : Math.min(edge / 2, 47); };
    const room = (part: 'header' | 'footer', k: PageKind) => { const side = part === 'header' ? 'top' : 'bottom', edge = side === 'top' ? top : bottom, more = (k.margin[side] ?? 96) - edge; return more > 0.5 ? edge + more - from(side, edge) : 0; };
    const counts = odd.boxes.concat(even.boxes).flatMap((b) => b.parts).filter((p): p is { counter: 'page'; style: CounterStyle } => 'counter' in p && p.counter === 'page');
    const fmt = counts[0]?.style ?? 'decimal';
    // The number of the chapter before the number of the page: Word has it of the section, with one of five signs.
    const chapter = odd.boxes.concat(even.boxes).flatMap((b) => b.parts.flatMap((p, i) => { const next = b.parts[i + 1], of = 'string' in p && next && 'counter' in next && next.counter === 'page' ? this.chapterOf(p.string) : undefined; return of && CHAPTER[of.after] ? [of] : []; }))[0] ?? this.runningChapter(odd.boxes.concat(even.boxes));
    const size = this.sizeOf(s.name), width = s.turn ? size.height : size.width, height = s.turn ? size.width : size.height, refs: string[] = [];
    // One that is as in the section before is not written: Word takes it from there.
    const ref = (part: 'header' | 'footer', type: string, id: string) => { if (this.refs.get(part + type) === id) return; this.refs.set(part + type, id); refs.push(`<w:${part}Reference w:type="${type}" r:id="${id}"/>`); };
    for (const part of ['header', 'footer'] as const) {
      if (!this.anyBoxes && !first1) continue;
      ref(part, 'default', this.headXml(part, odd, fmt, room(part, odd), width, chapter));
      if (this.evenOdd) ref(part, 'even', this.headXml(part, even, fmt, room(part, even), width, chapter));
      if (first1) ref(part, 'first', this.headXml(part, first1, fmt, room(part, first1), width, chapter));
    }
    const m = odd.margin, cols = s.cols, rtl = cols ? cols.dir === 'rtl' : s.rtl > 0 && !s.leftOut;
    const [i1, i2] = [cols?.insetLeft ?? 0, cols?.insetRight ?? 0], left = (m.left ?? 96) + (odd.turn ? 0 : i1), right = (m.right ?? 96) + (odd.turn ? 0 : i2);
    // Mirrored, Word's left is the inner side.
    let [l, r] = this.mirrored && rtl ? [right, left] : [left, right], over = top, under = bottom;
    // The columns' own room, on a page whose text is on its side: above and below.
    if (odd.turn) { over += odd.turn === 90 ? i1 : i2; under += odd.turn === 90 ? i2 : i1; }
    // On its side: what is at the right of the page is over the table (90), or under it.
    if (s.turn === 90) [over, r, under, l] = [right, bottom, left, top]; else if (s.turn) [over, r, under, l] = [left, top, right, bottom];
    const number = s.items.length ? firstOf(s.items[0]).format?.pageNumber : undefined;
    if (first1 && (Math.abs((first1.margin.left ?? 96) - (odd.margin.left ?? 96)) > 0.5 || Math.abs((first1.margin.right ?? 96) - (odd.margin.right ?? 96)) > 0.5)) this.lacks('side-margins');
    if (cols?.rule && (cols.rule.width > 1.01 || (cols.rule.style ?? 'solid') !== 'solid' || (colorOf(cols.rule.color) ?? '000000') !== '000000')) this.lacks('column-rule');
    if (cols?.stretch !== undefined) this.lacks('column-stretch');
    const grid = this.gridOf(s.items.flatMap((it) => ('block' in it ? [it.block] : [])));
    if (new Set(s.items.flatMap((it) => ('block' in it && it.block.format?.lineStep ? [Math.round((it.block.format.lineStep / this.multiple(it.block)) * 15)] : []))).size > 1) this.lacks('line-grid');
    const inside = new Set(s.items.map((it) => ('block' in it ? it.block : it.table) as unknown));
    const count = (n: Notes, tag: string) => {
      const one = [...n.auto.values()].find((x) => !n.splits.size || inside.has(x.place));
      return one ? `<w:${tag}><w:numFmt w:val="${FMT[one.fmt]}"/>${n.splits.size ? `${one.n > 1 ? `<w:numStart w:val="${one.n}"/>` : ''}<w:numRestart w:val="eachSect"/>` : tag === 'footnotePr' && this.page.noteRestart ? '<w:numRestart w:val="eachPage"/>' : ''}</w:${tag}>` : '';
    };
    return `<w:sectPr>${refs.join('')}${count(this.foot, 'footnotePr')}${count(this.end, 'endnotePr')}<w:type w:val="${s.type}"/><w:pgSz w:w="${tw(width)}" w:h="${tw(height)}"${width > height ? ' w:orient="landscape"' : ''}/><w:pgMar w:top="${tw(over)}" w:right="${tw(r)}" w:bottom="${tw(under)}" w:left="${tw(l)}" w:header="${tw(from('top', over))}" w:footer="${tw(from('bottom', under))}" w:gutter="0"/>${this.frame(odd, first1, top, bottom)}${odd.lineNumbers ? `<w:lnNumType w:countBy="${odd.lineNumbers.every}"${odd.lineNumbers.from === 1 ? '' : ` w:start="${odd.lineNumbers.from - 1}"`}${odd.lineNumbers.gap === undefined ? '' : ` w:distance="${tw(odd.lineNumbers.gap)}"`} w:restart="${{ page: 'newPage', section: 'newSection', document: 'continuous' }[odd.lineNumbers.restart]}"/>` : ''}<w:pgNumType w:fmt="${FMT[fmt]}"${number === undefined ? '' : ` w:start="${number}"`}${chapter ? ` w:chapStyle="${chapter.level}" w:chapSep="${CHAPTER[chapter.after]}"` : ''}/><w:cols${cols ? ` w:num="${cols.count}"` : ''} w:space="${tw(cols?.gap ?? 48)}"${cols?.rule ? ' w:sep="1"' : ''}${cols?.widths ? ` w:equalWidth="0">${columnRoom(cols, odd.turn ? height - over - under : width - left - right).map((c) => `<w:col w:w="${tw(c.width)}"${c.gap === undefined ? '' : ` w:space="${tw(c.gap)}"`}/>`).join('')}</w:cols>` : '/>'}${odd.align ? `<w:vAlign w:val="${{ center: 'center', end: 'bottom', justify: 'both' }[odd.align]}"/>` : ''}${first1 ? '<w:titlePg/>' : ''}${odd.turn ? `<w:textDirection w:val="${odd.turn === 90 ? 'tbRl' : 'btLr'}"/>` : ''}${rtl ? '<w:bidi/>' : ''}${grid ? `<w:docGrid w:type="lines" w:linePitch="${tw(grid)}"/>` : ''}${odd.notes?.columns ? `<w15:footnoteColumns w15:val="${odd.notes.columns.count}"/>` : ''}</w:sectPr>`;
  }
  /** The line around the pages: from the paper's edge, or from the text where that is farther than Word takes. */
  private frame(odd: PageKind, first: PageKind | undefined, top: number, bottom: number): string {
    const b = odd.border ?? first?.border;
    if (!b) return '';
    const on = !first ? '' : !odd.border ? ' w:display="firstPage"' : !first.border ? ' w:display="notFirstPage"' : '';
    const sides = (['top', 'left', 'bottom', 'right'] as const).filter((k) => b[k]?.line), edges = { top, bottom, left: odd.margin.left ?? 96, right: odd.margin.right ?? 96 };
    const space = (k: (typeof sides)[number], page: boolean) => (page ? b[k]!.at : edges[k] - b[k]!.at - b[k]!.line!.width) * 0.75;
    const page = sides.every((k) => space(k, true) <= 31.01);
    if (!page) this.framed = true;
    if (!page && sides.some((k) => space(k, false) < -0.01 || space(k, false) > 31.01)) this.lacks('far-border');
    return `<w:pgBorders w:offsetFrom="${page ? 'page' : 'text'}"${on}>${sides.map((k) => { const l = b[k]!.line!; if (l.art) return `<w:${k} w:val="${WORD_ARTS[l.art]}" w:sz="${/-/.test(l.art) ? Math.max(2, Math.min(96, Math.round((l.width * 0.75 - 1.5) * 8))) : Math.max(1, Math.min(31, Math.round(l.width * 0.75)))}" w:space="${Math.max(0, Math.min(31, Math.round(space(k, page))))}" w:color="${colorOf(l.color) ?? 'auto'}"/>`; return `<w:${k} w:val="${l.style === 'double' ? 'double' : l.style === 'dotted' ? 'dotted' : l.style === 'dashed' ? 'dashed' : 'single'}" w:sz="${Math.max(2, Math.min(96, Math.round((l.width * 0.75 * 8) / (l.style === 'double' ? 3 : 1))))}" w:space="${Math.max(0, Math.min(31, Math.round(space(k, page))))}" w:color="${colorOf(l.color) ?? 'auto'}"/>`; }).join('')}</w:pgBorders>`;
  }
  /** A line around the pages that is measured from the text: not from the heads. */
  private framed = false;
  private anyBoxes = false;
  private title = false;
  private firstOf(k: PageSetup['kinds']) { return this.odd === 'left' ? k.firstLeft : k.firstRight; }

  // ---- The file ---------------------------------------------------------------------------

  private sizeOf(name: string | undefined) { const { width, height } = pageSize(this.page, name); return { width: width || 793.7, height: height || 1122.5 }; }
  private get column() { const { margin: m, height: h } = this.page; if (this.page.kinds[this.odd].turn) return Math.max(1, (h ?? 1122.5) - (m.top ?? 96) - (m.bottom ?? 96)); return Math.max(1, (this.page.width ?? 793.7) - (this.page.margin.left ?? 96) - (this.page.margin.right ?? 96)); }
  private get theme() { return themeOf(stylesheetOf(this.doc)); }
  /** What a source is called in Word: letters and digits alone. */
  private tags = new Map<string, string>();
  private tagOf = (id: string): string => {
    let t = this.tags.get(id);
    if (!t) { const base = id.replace(/[^\p{L}\p{N}]+/gu, '').slice(0, 40) || 'Source', used = new Set(this.tags.values()); t = base; for (let n = 2; used.has(t); n++) t = `${base}${n}`; this.tags.set(id, t); }
    return t;
  };
  private sparse(xml: string) {
    if (!this.hyphens) xml = xml.replace(/<w:suppressAutoHyphens(?: [^>]*)?\/>/g, '');
    return this.grid ? xml : xml.replace(/<w:snapToGrid(?: [^>]*)?\/>/g, '');
  }
  private part(name: string, xml: string, part?: Part, type = name) {
    // Only where words are parted at all is there something to forbid.
    this.zip.set(`word/${name}.xml`, HEAD + withTheme(this.sparse(xml), this.theme));
    if (part?.rels.length) this.zip.set(`word/_rels/${name}.xml.rels`, part.xml);
    this.parts.push(`<Override PartName="/word/${name}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${type}+xml"/>`);
  }

  run(): Exported {
    const doc = this.doc, page = this.page;
    this.review();
    for (const b of doc.blocks) for (const a of b.anchors ?? []) if (!isMark(a)) this.targets.add(a.id);
    this.prepareStyles();
    const sides = [page.kinds, ...Object.values(page.named)], heads = headsOf;
    this.anyBoxes = sides.some((k) => [k.left, k.right, k.firstLeft, k.firstRight, k.openRight].some((x) => x?.boxes.length));
    this.evenOdd = sides.some((k) => heads(k.left) !== heads(k.right));
    if (sides.some((k) => k.blankLeft?.boxes.length || k.blankRight?.boxes.length)) this.lacks('blank-page');
    if (sides.some((k) => k.left.facing || k.right.facing)) this.lacks('facing-pages');
    if (page.cleanNumbers) this.lacks('clean-numbers');
    if (page.bleed) this.lacks('bleed');
    if (doc.blocks.some((b) => b.runs?.some((r) => r.image && spreadOf(r.image)))) this.lacks('spread');
    if (inksOf(stylesheetOf(doc)).size) this.lacks('inks');
    if (doc.blocks.some((b) => b.format?.hanging)) this.lacks('hanging');
    if (doc.blocks.some((b) => b.format?.noteRun)) this.lacks('note-run');
    if (doc.blocks.some((b) => b.format?.noteArea)) this.lacks('note-areas');
    const some = (k: 'margin' | 'around') => [page.kinds, ...Object.values(page.named)].some((kinds) => Object.values(kinds).some((x) => (x as PageKind | undefined)?.areas?.[k]));
    if (some('around')) this.lacks('around-notes');
    if (some('margin')) this.lacks('margin-notes');
    if (doc.blocks.some((b) => b.format?.grid && !b.cell && b.note === undefined)) this.lacks('baseline-grid');
    this.han = doc.blocks.some((b) => /[\u3040-\u30ff\u3400-\u9fff\uf900-\ufaff]/.test(b.text));
    this.limit = doc.blocks.find((b) => b.format?.hyphens === 'auto')?.format?.hyphenLimit;
    if (/--pagehtml-line-breaking\s*:\s*optimal/.test(stylesheetOf(doc).join('\n')) && doc.blocks.some((b) => b.format?.align === 'justify')) this.lacks('line-breaking');
    if (new Set([page.kinds, ...Object.values(page.named)].flatMap((k) => [k.left, k.right, k.firstLeft, k.firstRight, k.openLeft, k.openRight]).flatMap((k) => (k ? [k.background ?? ''] : []))).size > 1) this.lacks('page-colors');
    const { left, right } = page.kinds, near = (a: number | null, b: number | null) => Math.abs((a ?? 0) - (b ?? 0)) < 0.5;
    this.mirrored = !near(left.margin.left, left.margin.right) && near(left.margin.left, right.margin.right) && near(left.margin.right, right.margin.left);
    if (!this.mirrored && !(near(left.margin.left, right.margin.left) && near(left.margin.right, right.margin.right))) this.lacks('side-margins');

    // The flow in sections: a page of another name or number of columns starts one.
    const ends = new Set([...this.end.ids.keys()].flatMap((id) => this.end.blocks.get(id)!));
    const items = this.items(doc.blocks.filter((b) => b.note === undefined && !ends.has(b)), undefined), sections: Section[] = [];
    const breakOf = (it: Item) => ('block' in it ? it.block.format?.breakBefore : it.table.breakBefore);
    let colsSeen: number | undefined;
    // A caption over a table on its side goes to the section of the table, and so does one under it.
    const turnOf = (it: Item | undefined) => (it && 'table' in it && !pageKind(page, false, true, firstOf(it).format?.pageName).turn ? it.table.turn : undefined);
    const turnAt = (k: number): 90 | 270 | undefined => { const it = items[k], side = 'block' in it ? it.block.caption?.side : undefined; if (!side) return turnOf(it); const step = side === 'top' ? 1 : -1; let j = k; while (items[j] && 'block' in items[j] && firstOf(items[j]).caption?.side === side) j += step; return turnOf(items[j]); };
    for (const [at, it] of items.entries()) {
      const turn = turnAt(at);
      if (turn) this.lacks('sideways-table');
      const b = firstOf(it), name = b.format?.pageName, cols = b.multicol, last = sections[sections.length - 1];
      const opens = cols && cols.id !== colsSeen ? cols.breakBefore ?? breakOf(it) : breakOf(it);
      colsSeen = cols?.id;
      if (!last || last.turn !== turn || last.name !== name || last.cols?.id !== cols?.id || (opens && opens !== 'page') || b.format?.pageNumber !== undefined || this.foot.splits.has('block' in it ? b : it.table) || this.endsAt.has('block' in it ? b : it.table)) {
        const type = opens === 'left' || opens === 'right' ? (opens === this.odd ? 'oddPage' : 'evenPage') : !last || opens || last.name !== name || last.turn !== turn ? 'nextPage' : 'continuous';
        sections.push({ name, cols, type, rtl: 0, items: [], broke: !!opens || (!!last && (last.name !== name || last.turn !== turn)), ...(turn ? { turn } : {}) });
      }
      const s = sections[sections.length - 1];
      s.items.push(it); s.rtl += b.dir === 'rtl' ? 1 : -1;
    }
    if (!sections.length) sections.push({ cols: undefined, name: undefined, type: 'nextPage', rtl: page.direction === 'rtl' ? 1 : -1, items: [], broke: false });
    const firstKinds = (sections[0].name !== undefined && page.named[sections[0].name]) || page.kinds;
    const one = this.firstOf(firstKinds), rest = firstKinds[this.odd];
    this.title = differs(one, rest);

    const body: string[] = [];
    // What the last paragraph of the section before left under it.
    let under = 0;
    sections.forEach((s, k) => {
      const kinds = (s.name !== undefined && page.named[s.name]) || page.kinds, m = kinds[this.odd].margin;
      const size = this.sizeOf(s.name), across = Math.max(1, s.turn || kinds[this.odd].turn ? size.height - (m.top ?? 96) - (m.bottom ?? 96) : size.width - (m.left ?? 96) - (m.right ?? 96));
      // In columns, the narrowest: a table is made for it, and a paragraph's place there says how wide a picture may be.
      const narrow = s.cols ? Math.min(...columnRoom(s.cols, across - s.cols.insetLeft - s.cols.insetRight).map((c) => c.width)) : across;
      if (!this.older && !s.cols && s.items.some((it) => 'table' in it && this.outLeft(it.table, across))) s.leftOut = true;
      const sect = this.sect(s, k === 0, sections[k - 1]), last = k === sections.length - 1;
      let after = under;
      s.items.forEach((it, i) => {
        const end = i === s.items.length - 1 && !last, noBreak = i === 0 && (k === 0 || s.broke);
        if ('table' in it) {
          const after1 = s.items[i + 1];
          if (it.table.breakBefore && !noBreak) body.push(thin('<w:pageBreakBefore/>')); else if (i && 'table' in s.items[i - 1] && !it.table.frame) body.push(thin());
          if (it.lead) body.push(thin().replace('</w:p>', `${this.leads(it, this.main, across)}</w:p>`));
          body.push(this.table(it, this.main, s.cols ? narrow + s.cols.insetLeft + s.cols.insetRight : across, s.cols, after1 && 'block' in after1 ? after1.block : undefined));
          after = 0;
          this.follows = false;
          if (end) body.push(thin().replace('</w:pPr>', `${sect}</w:pPr>`)); else if (i === s.items.length - 1) body.push(thin());
          return;
        }
        // An empty line that ended the section would stand at the end of the line before it: one more ends it, and is not seen. Not where a mark is a recorded change (convert.ts).
        const seen = it.block, before = s.items[i - 1], apart = end && !!before && 'block' in before && !before.block.end && !seen.end && !seen.text.trim() && !seen.runs?.some((r) => r.image);
        const p = this.paragraph(it.block, this.main, s.cols, narrow, after, { below: below(s.items[i + 1]), noBreak, opens: i === 0 && k > 0 && !!s.broke, lead: this.leads(it, this.main, s.cols ? narrow + s.cols.insetLeft + s.cols.insetRight : across), ...(end && !apart ? { sect } : {}) });
        this.follows = !!it.block.format?.marker;
        after = p.after;
        body.push(p.xml);
        if (apart) body.push(`<w:p><w:pPr><w:spacing w:before="0" w:after="${tw(after)}"/>${sect}</w:pPr></w:p>`);
      });
      under = after;
      if (last) { if (!s.items.length) body.push('<w:p/>'); body.push(sect); }
    });

    const paper = page.kinds[this.odd].background;
    const has = { foot: this.foot.ids.size > 0, end: this.end.ids.size > 0 };
    if (has.foot || this.foot.blocks.size) this.notesXml('footnote', this.foot);
    if (has.end) this.notesXml('endnote', this.end);
    this.part('styles', this.stylesXml());
    if (this.lists.nums.length) this.part('numbering', `<w:numbering ${NS}>${this.lists.xml}</w:numbering>`);
    // Word has one distance between fixed stops for the whole file.
    const stop = tw(doc.blocks.find((b) => b.format)?.format?.tabSize ?? 48);
    const limit = this.limit;
    const seps = (kind: string) => `<w:${kind}Pr>${kind === 'endnote' && this.endsAt.size ? '<w:pos w:val="sectEnd"/>' : ''}<w:${kind} w:id="-1"/><w:${kind} w:id="0"/></w:${kind}Pr>`;
    this.part('settings', `<w:settings ${NS}>${paper ? '<w:displayBackgroundShape/>' : ''}${this.mirrored ? '<w:mirrorMargins/>' : ''}${this.framed ? '<w:bordersDoNotSurroundHeader/><w:bordersDoNotSurroundFooter/>' : ''}${trackOf(this.doc) ? '<w:trackRevisions/>' : ''}${stop === 720 ? '' : `<w:defaultTabStop w:val="${stop}"/>`}${this.hyphens ? `<w:autoHyphenation/>${limit?.lines ? `<w:consecutiveHyphenLimit w:val="${limit.lines}"/>` : ''}<w:hyphenationZone w:val="${tw(limit?.zone ?? 0)}"/>${limit?.caps === false ? '<w:doNotHyphenateCaps/>' : ''}` : ''}${this.evenOdd ? '<w:evenAndOddHeaders/>' : ''}<w:characterSpacingControl w:val="doNotCompress"/>${has.foot ? seps('footnote') : ''}${has.end ? seps('endnote') : ''}<w:compat>${this.gridInCells ? '<w:adjustLineHeightInTable/>' : ''}<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${this.older ? 14 : 15}"/></w:compat></w:settings>`);
    const themed = themeXml(stylesheetOf(doc), (f) => this.fontOf(f, []));
    if (themed) {
      this.zip.set('word/theme/theme1.xml', HEAD + themed);
      this.parts.push('<Override PartName="/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>');
      this.main.rel('theme', 'theme/theme1.xml');
    }
    this.part('fontTable', `<w:fonts ${NS}>${[...this.fonts].sort().map((f) => `<w:font w:name="${esc(f)}">${INSTEAD[f] ? `<w:altName w:val="${INSTEAD[f]}"/>` : ''}</w:font>`).join('')}</w:fonts>`);
    for (const [name, on] of [['styles', true], ['settings', true], ['fontTable', true], ['numbering', this.lists.nums.length > 0], ['footnotes', has.foot || this.foot.blocks.size > 0], ['endnotes', has.end]] as const) if (on) this.main.rel(name, `${name}.xml`);
    const sources = sourcesOf(doc);
    if (sources.length) {
      this.zip.set('customXml/item1.xml', HEAD + sourcesXml(sources, citeStyleOf(doc), this.tagOf));
      this.zip.set('customXml/itemProps1.xml', `${HEAD}<ds:datastoreItem ds:itemID="{5F6A2A6C-6F0B-4E0E-9B53-3B0C2B1D7A11}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="http://schemas.openxmlformats.org/officeDocument/2006/bibliography"/></ds:schemaRefs></ds:datastoreItem>`);
      this.zip.set('customXml/_rels/item1.xml.rels', `${HEAD}<Relationships xmlns="${PKG}/relationships"><Relationship Id="rId1" Type="${REL}/customXmlProps" Target="itemProps1.xml"/></Relationships>`);
      this.parts.push('<Override PartName="/customXml/itemProps1.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/>');
      this.main.rel('customXml', '../customXml/item1.xml');
    }
    this.part('document', `<w:document ${NS}>${paper ? `<w:background w:color="${colorOf(paper) ?? 'FFFFFF'}"/>` : ''}<w:body>${this.moves(body.join(''))}</w:body></w:document>`, this.main, 'document.main');
    this.zip.set('docProps/core.xml', `${HEAD}<cp:coreProperties xmlns:cp="${PKG}/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">${core({ ...this.o.details, title: this.o.details?.title ?? this.o.title })}</cp:coreProperties>`);
    this.zip.set('_rels/.rels', `${HEAD}<Relationships xmlns="${PKG}/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="${PKG}/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>`);
    this.zip.set('[Content_Types].xml', `${HEAD}<Types xmlns="${PKG}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="jpeg" ContentType="image/jpeg"/>${['gif', 'bmp', 'tiff'].map((x) => `<Default Extension="${x}" ContentType="image/${x}"/>`).join('')}<Default Extension="emf" ContentType="image/x-emf"/><Default Extension="wmf" ContentType="image/x-wmf"/>${this.parts.join('')}<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>`);
    return { bytes: this.zip.packed(), report: this.report };
  }
}

const headsOf = (k: PageKind) => JSON.stringify(k.boxes.map((b) => [b.name, b.parts, b.style.key]));
/** A first page that is not as the others: in what stands on it, or in its margins above and below. */
const differs = (a: PageKind, b: PageKind) => headsOf(a) !== headsOf(b) || JSON.stringify(a.border) !== JSON.stringify(b.border) || (['top', 'bottom'] as const).some((k) => Math.abs((a.margin[k] ?? 96) - (b.margin[k] ?? 96)) > 0.5);
const firstOf = (it: Item) => ('block' in it ? it.block : it.blocks[0]);

interface Section { name: string | undefined; cols: MultiCol | undefined; type: string; rtl: number; /** A table goes out at the left: in a section from right to left Word moves it to the edge of the text. */ leftOut?: true; items: Item[]; broke: boolean; /** A table on its side: the section is of pages that lie on theirs. */ turn?: 90 | 270 }
/** The room a table asks for above it: Word's tables have none, so the paragraph before leaves it. */
const below = (next: Item | undefined) => (next && 'table' in next && !next.table.float ? next.table.marginBefore : 0);
/** Lines of a paragraph that stand in the middle (last.ts): where each starts, the tab they stand on (0: none), and how the paragraph is aligned. */
interface Middle { at: readonly number[]; tab: number; jc: string }
const seeThrough = (c: string) => /^#(?:[0-9a-f]{3}[0-9a-e]|[0-9a-f]{6}(?!ff)[0-9a-f]{2})$/i.test(c) || (/^(?:rgb|hsl)a?\(.*[,/]\s*(?:0?\.\d+|0|\d{1,2}(?:\.\d+)?%)\s*\)$/i.test(c) && (/^(?:rgb|hsl)a\(/i.test(c) || c.includes('/')));
const edge = (b: { width: number; style: string }) => (b.style === 'none' || b.style === 'hidden' ? 0 : b.width);
const tcW = (px: number) => (px ? `<w:tcW w:w="${tw(px)}" w:type="dxa"/>` : '<w:tcW w:w="0" w:type="auto"/>');
const reviewOf = (s: InlineStyle) => (hiddenText(s) ? 'hidden ' : '') + (s.wrap?.some(isTextMark) ? JSON.stringify(textMarksOf(s)) : '') + (s.wrap ? formOf(s)?.id ?? '' : '') + (s.wrap?.some(isReview) ? JSON.stringify([lookChangeOf(s)?.attrs, ...(['ins', 'del'] as const).map((k) => changeOf(s, k)?.attrs), commentsAt(s)]) : '');
const charOf = (s: InlineStyle) => (s.wrap ?? []).flatMap(classesOf).join(' ');
const decodeSafe = (s: string) => { try { return decodeURIComponent(s); } catch { return s; } };
/** A character style against the one it is based on: what neither says is the paragraph's. */
const over2 = (p: Props, base?: Props): Props => (base ? Object.fromEntries(Object.entries(p).filter(([k, v]) => base[k] !== v)) : p);
