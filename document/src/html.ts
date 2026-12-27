// A document in the profile's HTML → blocks with styled runs. The HTML is parsed the way a
// browser does it (parse5 in parse.ts, or the browser's own tree in a saved file); our cascade (style.ts) computes each element's style; block boxes
// become blocks, inline content becomes runs, as CSS's box generation would make them.
import { isComment, isEndnote, isReviewRegion } from './roles';
import { commentsAt, isReview } from './review';
import { plainLines, saidLines, saidText, type SaidNode } from './said';
import { atOnce, type Steps } from './steps';
import { embeddedFonts, FONTS_NOTE } from './fonts';
import { realFonts } from './theme';
import { imageInfo, mathImage } from './image';
import { readMath, type MathNode } from './math';
import { readSvg } from './svg';
import { isWasAttr, markOf, splitWas } from './was';
import { apartIds, BLOCK_ID, blockEndOf, blockIdOf, type BlockEnd } from './blockid';
import { readingOf } from './ruby';
import { normalRuns, TEMPLATE_NAME, cellSource, tableSource, styleId, styleKey, withWrap, wrapKey, KEEP, POINT, isMark, noteOf, type Wrap, type BlockCounters, type BlockFormat, type BlockSource, type Block, type BlockBox, type Caption, type CellPos, type MultiCol, type InlineImage, type InlineStyle, type Run, type Share, type SourceTree, type TablePos } from './model';
import { Look, carried } from './dress';
import { letterLook, onLine } from './letters';
import { openedPart, PART } from './structure';
import { borderWidth, drawnStyle, Cascade, INITIAL, lineHeightPx, type Computed, type Element } from './style';
import { Counters, markerOf, parseMarker } from './tabs';
import { formatCounter, parseStringSet, parseField, readPageSetup, type CounterStyle, type PageKind, type PageSetup, type StringSet } from './page';

export type { PageSetup } from './page';

/** A node of a parsed HTML tree, in parse5's shape; a browser's DOM gives the same (see the renderer's self.ts). */
export interface HtmlNode {
  nodeName: string;
  tagName?: string;
  attrs?: { name: string; value: string; prefix?: string }[];
  childNodes?: HtmlNode[];
  content?: HtmlNode;
  value?: string;
  /** A comment's text. */
  data?: string;
  parentNode?: HtmlNode | null;
}


export interface ReadResult {
  blocks: Omit<Block, 'id' | 'version'>[];
  page: PageSetup;
  /** Families named in font-family anywhere, to load. */
  families: Set<string>;
  /** What the engine skipped or does not handle yet, with counts. */
  report: Map<string, number>;
  /** The parsed file, which the blocks' sources point into. */
  tree: SourceTree;
}

function toElement(n: HtmlNode, parent: Element | null): Element {
  const attrs: Record<string, string> = {};
  for (const a of n.attrs ?? []) attrs[a.name.toLowerCase()] = a.value;
  // A part whose end was lost has text of the document in it, which is not hidden with it.
  if (openedPart(n)) { delete attrs.hidden; delete attrs[PART]; }
  const el: Element = { tag: (n.tagName ?? n.nodeName).toLowerCase(), attrs, parent, prev: null, children: [], src: n, srcIndex: [] };
  let prev: Element | null = null;
  (n.childNodes ?? []).forEach((c, i) => {
    if (c.nodeName === '#text') { el.children.push(c.value ?? ''); el.srcIndex!.push(i); }
    else if (c.tagName) {
      const child = toElement(c, el);
      child.prev = prev;
      prev = child;
      el.children.push(child);
      el.srcIndex!.push(i);
    }
  });
  return el;
}

/** The edition a file is of, by what its declarations say: a number they all agree on, each of them a whole number from 1. Undefined: none is settled. */
export const settledEdition = (said: readonly string[]): number | undefined => (said.length && said.every((v) => v === said[0] && /^[1-9]\d{0,8}$/.test(v)) ? +said[0] : undefined);

/** The format edition this reader implements. */
export const PROFILE_VERSION = 1;

/** The page of a file that says nothing of one. */
const PLAIN_PAGE = '@page { size: 210mm 297mm; margin: 25mm; }';

/** Which way lines on their side go: down, or up. */
const turnOf = (writingMode: string): 90 | 270 | undefined => (/^(vertical|sideways)-rl$/.test(writingMode) ? 90 : writingMode === 'sideways-lr' ? 270 : undefined);
const BLOCKISH = new Set(['block', 'list-item']);

/** An element's borders: the used width of each side, and those that are drawn, with their color. */
function borders(c: Computed): { width: { top: number; right: number; bottom: number; left: number }; border?: NonNullable<BlockBox['border']> } {
  const width = { top: borderWidth(c.borderTop), right: borderWidth(c.borderRight), bottom: borderWidth(c.borderBottom), left: borderWidth(c.borderLeft) };
  const border: NonNullable<BlockBox['border']> = {};
  for (const side of ['top', 'right', 'bottom', 'left'] as const) {
    if (!width[side]) continue;
    const b = c[`border${side[0].toUpperCase()}${side.slice(1)}` as 'borderTop'];
    border[side] = { width: width[side], color: /^currentcolor$/i.test(b.color) ? c.color : b.color, ...(drawnStyle(b.style) ? { style: drawnStyle(b.style) } : {}) };
  }
  return Object.keys(border).length ? { width, border } : { width };
}

type Drawn = ReturnType<typeof borders>;
const HARD: Record<string, number> = { double: 4, solid: 3, dashed: 2, dotted: 1 };
/**
 * `border-collapse: collapse`: of the lines two cells say for the edge between them
 * one is drawn, and it is whole in one of them. `hidden` beats all, then the wider, then the
 * style (CSS 2.1 §17.6.2.1), then the cell above or at the start. An edge with several cells
 * across it, which do not say the same, is theirs to draw.
 */
const holdsTable = (el: Element): boolean => el.children.some((c) => typeof c !== 'string' && (c.tag === 'table' || holdsTable(c)));
function sharedLines(rows: { td: Element; c: Computed }[][], table: Computed): Map<Element, Drawn> {
  type Side = 'top' | 'right' | 'bottom' | 'left';
  type Cell = { td: Element; c: Computed; row: number; col: number; rows: number; cols: number; says: Drawn; out: NonNullable<Drawn['border']> };
  const grid: Cell[][] = rows.map(() => []), cells: Cell[] = [], own = borders(table);
  const start: Side = table.direction === 'rtl' ? 'right' : 'left', end: Side = start === 'left' ? 'right' : 'left';
  rows.forEach((row, r) => {
    let col = 0;
    for (const { td, c } of row) {
      while (grid[r][col]) col++;
      const span = (a: string | undefined, none: number) => { const n = a && /^\d+$/.test(a.trim()) ? +a : 1; return n === 0 ? none : Math.max(1, n); };
      const cell: Cell = { td, c, row: r, col, cols: Math.min(span(td.attrs.colspan, 1), 1000), rows: Math.min(span(td.attrs.rowspan, rows.length - r), rows.length - r), says: borders(c), out: {} };
      for (let y = r; y < r + cell.rows; y++) for (let x = col; x < col + cell.cols; x++) grid[y][x] = cell;
      cells.push(cell);
      col += cell.cols;
    }
  });
  const styleOf = (c: Computed, side: Side) => c[`border${side[0].toUpperCase()}${side.slice(1)}` as 'borderTop'].style;
  const facing: Record<Side, Side> = { top: 'bottom', bottom: 'top', left: 'right', right: 'left' };
  type Line = NonNullable<Drawn['border']>['top'];
  const wins = (x: Cell, a: Side, y: Cell | undefined): Line => {
    if (styleOf(x.c, a) === 'hidden' || styleOf(y?.c ?? table, y ? facing[a] : a) === 'hidden') return undefined;
    const p = x.says.border?.[a], q = y ? y.says.border?.[facing[a]] : own.border?.[a];
    if (!p || !q) return p ?? q;
    const hard = (l: NonNullable<Line>) => HARD[l.style ?? 'solid'] ?? 0;
    return q.width > p.width || (q.width === p.width && hard(q) > hard(p)) ? q : p;
  };
  /** The cells across a side, one for each row or column it runs along, and the line there. */
  const along = (x: Cell, side: Side) => Array.from({ length: side === 'top' || side === 'bottom' ? x.cols : x.rows }, (_, k) => {
    const over = side === 'top' ? grid[x.row - 1]?.[x.col + k] : side === 'bottom' ? grid[x.row + x.rows]?.[x.col + k] : grid[x.row + k]?.[side === start ? x.col - 1 : x.col + x.cols];
    return { over, line: over && (side === 'top' || side === start) ? wins(over, facing[side], x) : wins(x, side, over) };
  });
  const same = (a: Line, b: Line) => a === b || (!!a && !!b && a.width === b.width && a.color === b.color && a.style === b.style);
  const left = new Set<string>(), key = (x: Cell, side: Side) => `${x.row} ${x.col} ${side}`;
  const widest = (ls: Line[]) => ls.reduce<Line>((a, b) => (!a || (b && b.width > a.width) ? b ?? a : a), undefined);
  for (const x of cells) for (const side of ['bottom', end] as const) {
    const all = along(x, side);
    if (all.every((l) => l.over) && !all.every((l) => same(l.line, all[0].line))) left.add(key(x, side));
    else { const l = widest(all.map((a) => a.line)); if (l) x.out[side] = l; }
  }
  for (const x of cells) for (const side of ['top', start] as const) {
    const l = widest(along(x, side).filter((a) => !a.over || left.has(key(a.over, facing[side]))).map((a) => a.line));
    if (l) x.out[side] = l;
  }
  return new Map(cells.map((x) => [x.td, { width: { top: x.out.top?.width ?? 0, right: x.out.right?.width ?? 0, bottom: x.out.bottom?.width ?? 0, left: x.out.left?.width ?? 0 }, ...(Object.keys(x.out).length ? { border: x.out } : {}) }]));
}

/** What of an image's style says how it is drawn and where it stands. */
function placeOf(c: Computed, info: { width: number; height: number }): Partial<InlineImage> {
  const side = (px: number, pct: number): Share => (pct ? { pct, px } : px), { border } = borders(c);
  const cut = c.viewBox?.map((v, k) => (typeof v === 'number' ? (k % 2 ? (info.width ? v / info.width : 0) : info.height ? v / info.height : 0) : v.pct / 100));
  return {
    ...(!c.absolute && (c.marginTop || c.marginRight || c.marginBottom || c.marginLeft || c.marginLeftPct || c.marginRightPct) ? { margin: { top: c.marginTop, right: side(c.marginRight, c.marginRightPct), bottom: c.marginBottom, left: side(c.marginLeft, c.marginLeftPct) } } : {}),
    ...(border ? { border } : {}),
    // What would leave nothing of it is no cut.
    ...(cut?.some((x) => x) && cut[0] + cut[2] < 1 && cut[1] + cut[3] < 1 ? { view: cut as [number, number, number, number] } : {}),
    ...(c.rotate % 360 ? { rotate: ((c.rotate % 360) + 360) % 360 } : {}),
    ...(c.fade < 1 ? { fade: c.fade } : {}), ...(c.tone && (c.tone.grey > 0 || c.tone.light !== 1) ? { tone: c.tone } : {}),
    ...(c.scale[0] < 0 || c.scale[1] < 0 ? { mirror: { x: c.scale[0] < 0, y: c.scale[1] < 0 } } : {}),
    ...(c.absolute ? { place: { x: c.placeX, y: c.placeY, z: c.zIndex } } : c.float === 'left' || c.float === 'right' ? { float: c.float, ...(c.shapeTop > 0 ? { shapeTop: c.shapeTop } : {}), ...(c.shapeSides ? { shapeSides: c.shapeSides } : {}), ...(c.wrapBoth ? { both: true as const } : {}), ...(c.shape ? { shape: c.shape } : {}) } : {}),
  };
}

/**
 * Read a profile document. `extraCss` is added after the document's own <style> (a book
 * preset, say). Pass `body` to read only the content and take the head from elsewhere.
 */
/** A piece of inline content: text in a style, a footnote call, a page reference, or an anchor (no text; an inline node kept aside is an anchor too, KEEP). */
type Seg = { text: string; style: InlineStyle; note?: string; ref?: Run['ref']; anchor?: string; image?: InlineImage; /** A line break: its own style, in its own elements. */ own?: InlineStyle; /** Its tabs are tabs (`white-space: pre`). */ tabs?: true; /** After text put in or taken out with the end of its paragraph. */ end?: BlockEnd };

const wrapOf = (n: Element): Wrap => ({ tag: n.tag, attrs: ((n.src as HtmlNode).attrs ?? []).filter((a) => a.name !== 'id') });

const textOf = (n: Element | string): string => (typeof n === 'string' ? n : n.children.map(textOf).join(''));

/** Read a parsed document: its `html` element. */
/** Read part of a document that was read before (reform.ts): with its cascade, and with calls and references as they are. */
export interface PartOptions { cascade: Cascade; edition: number; page: PageSetup; /** The numbers where the part starts. */ counters?: Counters }

/** `hidden`: text under `display: none` is read as text that is seen, and says so (`hiddenOf`, Block.hidden). It is written back hidden. */
export interface ReadOptions { hidden?: boolean }

export const readTree = (top: HtmlNode, extraCss: string[] = [], part?: PartOptions, o?: ReadOptions): ReadResult => atOnce(readTreeSteps(top, extraCss, part, o));

/** The same in steps (steps.ts), about one to a block. */
export function* readTreeSteps(top: HtmlNode, extraCss: string[] = [], part?: PartOptions, o?: ReadOptions): Steps<ReadResult> {
  const root = toElement(top, null);
  const tree: SourceTree = { root: top.parentNode ?? top, keeps: [], sources: [], sheets: [] };
  /** An inline node the model does not hold: put aside, with an anchor where it stands. */
  const keep = (n: Element, c: Computed, out: Seg[]) => { out.push({ text: '', style: inline(c), anchor: KEEP + tree.keeps.length }); tree.keeps.push(n.src); };
  /** Elements whose lasting id a block has already. */
  const begun = new Set<unknown>();
  const css: string[] = [];
  const ownCss: string[] = [];
  const editions: string[] = [];
  const findStyles = (el: Element, inHead = false) => {
    if (el.tag === 'style') {
      const text = el.children.filter((c) => typeof c === 'string').join('');
      css.push(text);
      if (!text.startsWith(FONTS_NOTE) && el.attrs['data-pagehtml-print'] === undefined) { ownCss.push(text); tree.sheets!.push(el.src); }
    }
    if (inHead && el.tag === 'meta' && /^pagehtml$/i.test(el.attrs.name ?? '')) editions.push(el.attrs.content ?? '');
    if (el.tag === 'meta' && el.attrs.name === 'pagehtml-track') tree.track = tree.trackRead = el.attrs.content?.trim().toLowerCase() === 'on';
    if (el.tag === 'meta' && el.attrs.name === 'pagehtml-template') { const name = el.attrs.content?.trim() ?? ''; if (TEMPLATE_NAME.test(name)) tree.template = tree.templateRead = name; }
    for (const c of el.children) if (typeof c !== 'string') findStyles(c, inHead || el.tag === 'head');
  };
  findStyles(root);
  // Where no edition is settled (structure.ts) the text is read as of this one, and is not written over the file.
  const settled = settledEdition(editions), edition = part?.edition ?? settled ?? PROFILE_VERSION;
  tree.edition = edition;
  const cascade = part?.cascade ?? new Cascade([...([...css, ...extraCss].some((t) => /@page\b/.test(t)) ? [] : [PLAIN_PAGE]), ...css, ...extraCss]);
  if (o?.hidden) cascade.showing ??= new WeakSet();
  // What the elements come to; the stylesheet's own report is added at the end.
  const report = new Map<string, number>();
  tree.found = report;
  /** The node the walk is at, for whoever asks where something was found. */
  let now: unknown;
  const foundAt = (tree.foundAt = new Map<string, unknown[]>());
  const bump = (k: string) => { report.set(k, (report.get(k) ?? 0) + 1); if (now) (foundAt.get(k) ?? foundAt.set(k, []).get(k)!).push(now); };
  // A file from a newer profile is read as far as this one goes, with a report.
  if (settled !== undefined && settled > PROFILE_VERSION) bump(`profile ${settled} (reader knows ${PROFILE_VERSION})`);
  if (editions.length && settled === undefined) bump(`edition not settled: ${[...new Set(editions)].map((v) => `"${v.slice(0, 20)}"`).join(', ')}`);
  const families = new Set<string>();
  const htmlComputed = cascade.compute(root, null);
  const rootDir = htmlComputed.direction;
  const blocks: Omit<Block, 'id' | 'version'>[] = [];
  const interned = new Map<string, InlineStyle>();

  const inline = (c: Computed, wrap?: readonly Wrap[]): InlineStyle => {
    const lh = lineHeightPx(c);
    const key = styleKey({ ...c, lineHeight: lh });
    const id = styleId({ key, wrap } as InlineStyle);
    let s = interned.get(id);
    if (!s) {
      s = { key, fontFamily: c.fontFamily, fontSize: c.fontSize, fontWeight: c.fontWeight, fontStyle: c.fontStyle, fontKerning: c.fontKerning, lang: c.lang, verticalAlign: c.verticalAlign, lineHeight: lh, textDecoration: c.textDecoration, color: c.color, backgroundColor: c.backgroundColor };
      if (c.letterSpacing) s.letterSpacing = c.letterSpacing;
      Object.assign(s, letterLook(c));
      withWrap(s, wrap);
      interned.set(id, s);
      for (const f of realFonts(c.fontFamily)) families.add(f);
    }
    return s;
  };

  // Margins that meet between two blocks collapse into one (CSS 2.1 §8.3.1): we collect
  // every margin since the last block, and the next block gets max(positive) + min(negative).
  /** The last block since this one, past the notes: a note stands out of what it is written in. */
  const lastIn = (from: number) => { let i = blocks.length - 1; while (i >= from && blocks[i].note !== currentNote) i--; return i >= from ? blocks[i] : null; };
  let pendingMargins: number[] = [];
  /** The margin-tops among pendingMargins: of the elements opened since the last block. */
  let pendingTops: number[] = [];
  /** The `break-inside: avoid` element the walk is in, by number. */
  let avoidGroup: number | undefined;
  let groups = 0;
  /** An element that starts: whether it is the outermost with `break-inside: avoid`, whose group is then open. */
  const opened = (c: Computed): boolean => {
    if (avoidGroup !== undefined || (c.breakInside !== 'avoid' && c.breakInside !== 'avoid-page')) return false;
    avoidGroup = ++groups;
    return true;
  };
  /** A forced break before the next block: a side wins over `page`; of two sides, the later. */
  let pendingBreak: 'page' | 'left' | 'right' | undefined;
  /** A column break before the next block. */
  let pendingColumn = false;
  /** `string-set` of elements opened since the last block, with the element that set it. */
  let pendingStrings: { owner: Element; set: StringSet }[] = [];
  /** Ids of elements that started and made no block yet: they point at the next block's start. */
  let pendingAnchors: string[] = [];
  /** The line grids, by the style each was made with: its blocks share one. */
  const grids = new Map<Computed, NonNullable<BlockFormat['grid']>>();
  /** What the list item the walk is in gives its first block. */
  let pendingMarker: Partial<BlockFormat> | undefined;
  /** What the elements opened since the last block do to the counters, when they draw no marker. */
  let pendingCounts: BlockCounters | undefined;
  /** `counter-set: page N` of the elements that open here. */
  let pendingNumber: number | undefined;
  let counters: Counters | undefined;
  let lastBlock: Omit<Block, 'id' | 'version'> | null = null;
  /** The footnote the walk is in: its `id`. */
  let currentNote: string | undefined;
  /** Whether the note being read shares a line with the one before it. */
  let currentRun: Computed['noteRun'], currentArea: string | undefined;
  /** The endnote it is in. */
  let currentEnd: string | undefined;
  /** `float: footnote` elements met in the block being collected: each becomes a note after it. */
  let pendingFloats: { id: string; segs: Seg[]; c: Computed; node: unknown }[] = [];
  /** The page name of the elements the walk is in (`page`), and of the last block in the flow. */
  let currentPage: string | undefined;
  let lastFlowPage: string | undefined | null = null;
  let floatNotes = 0;
  const forcedBreak = (v: string) => {
    // A column break counts in columns only (CSS Fragmentation 3: no column to break out of).
    if (v === 'column') { if (currentMulticol) pendingColumn = true; return; }
    // recto and verso by the page progression: the first page is recto (CSS Paged Media 3, §3.4).
    const side = v === 'left' || v === 'right' ? v : v === 'recto' ? (rootDir === 'rtl' ? 'left' : 'right') : v === 'verso' ? (rootDir === 'rtl' ? 'right' : 'left') : null;
    if (side) pendingBreak = side;
    else if (v === 'page' && !pendingBreak) pendingBreak = 'page';
  };
  // Two blocks on pages of different names: a page break between them (CSS Paged Media 3, §5.1).
  // Columns and a table that start such a page break as a whole.
  const otherPage = () => {
    if (currentNote !== undefined) return;
    if (lastFlowPage !== null && lastFlowPage !== currentPage) forcedBreak('page');
    lastFlowPage = currentPage;
  };
  const collapse = (ms: number[]) => Math.max(0, ...ms) + Math.min(0, ...ms);

  /** A cell came or went with its rows when every one of them did. */
  const rowsChange = (rows: Element[]) => { const k = markOf(wrapOf(rows[0]))?.kind; return k && rows.every((r) => markOf(wrapOf(r))?.kind === k) ? k : undefined; };
  /** A line break is of the text before it; not when a reviewer put it in, took it out or spoke of it, and not of that text. */
  const said = (s: InlineStyle | undefined) => wrapKey(s?.wrap?.filter((w) => w.hidden || isReview(w)));
  const breakStyle = (before: InlineStyle | undefined, own: InlineStyle, c: Computed) => (said(before) === said(own) ? before ?? inline(c) : own);

  /** The last block emitted, when a space at the start of the one after it is a space at its end. */
  let spaceAfter: Omit<Block, 'id' | 'version'> | null = null;
  const inChange = (s: InlineStyle) => s.wrap?.find((w) => w.tag === 'ins' || w.tag === 'del')?.tag;
  /** Inline content of a block → text and runs, with white space collapsed as `white-space: normal` does. */
  function emit(segments: Seg[], c: Computed, insets: { left: number; right: number }, tag: string, src?: Omit<BlockSource, 'tree'>, box?: BlockBox) {
    // In pieces, as many as its characters: text put together and looked at one by one takes the square of its length.
    const parts: string[] = [];
    const lead = new Set<string>();
    const styles: InlineStyle[] = [];
    const notes: (Seg | undefined)[] = [];
    const anchors: { id: string; offset: number }[] = pendingAnchors.map((id) => ({ id, offset: 0 }));
    for (const seg of segments) {
      if (seg.anchor !== undefined) { anchors.push({ id: seg.anchor, offset: styles.length }); continue; }
      const mark = seg.note !== undefined || seg.ref || seg.image ? seg : undefined;
      for (const ch of seg.text) {
        const isBreak = ch === '\n' && seg.style.key === '\u0000br';
        let out = isBreak ? '\n' : ch === '\t' && seg.tabs ? ch : /[ \t\n\r\f]/.test(ch) ? ' ' : ch;
        const prev = parts[parts.length - 1];
        // Of two spaces, one in text that was put in or taken out and one beside it, the one that stays is the one
        // beside it: when the change is settled the words around it are still apart.
        if (out === ' ' && prev === ' ' && inChange(styles[styles.length - 1]) && !inChange(seg.style) && !mark && !notes[notes.length - 1]) styles[styles.length - 1] = seg.style;
        if (out === ' ' && prev === undefined) lead.add(inChange(seg.style) ?? 'text');
        // One of each stays with its own: only one of the two texts will be there.
        const each = out === ' ' && prev === ' ' && inChange(seg.style) && inChange(styles[styles.length - 1]) && inChange(seg.style) !== inChange(styles[styles.length - 1]);
        // A space beside a line break that may go, and is not of its change, is what is between the words then.
        const went = prev === '\n' ? inChange(styles[styles.length - 1]) : undefined, goes = isBreak && prev === ' ' ? inChange(seg.own!) : undefined;
        if (!each && out === ' ' && (prev === undefined || prev === ' ' || (prev === '\n' && !(went && went !== inChange(seg.style))))) continue;
        if (out === '\n' && prev === ' ' && !(goes && goes !== inChange(styles[styles.length - 1]))) { parts.pop(); styles.pop(); notes.pop(); }
        for (let k = 0; k < out.length; k++) { styles.push(isBreak ? breakStyle(styles[styles.length - 1], seg.own!, c) : seg.style); notes.push(isBreak ? undefined : mark); }
        parts.push(out);
      }
    }
    // Spaces at the end go; line feeds stay. The last <br> of a block opens no line of its
    // own, every one before it opens an empty line, and a block of only <br> is one empty
    // line (CSS 2.1 §16.6.1; the line breaker sets a line feed at the very end as no line).
    const ends = () => parts[parts.length - 1] === ' ';
    // More than one when text taken out and text put in end here, each with its own.
    const trail = new Set<string>();
    while (ends()) { trail.add(inChange(styles[styles.length - 1]) ?? 'text'); parts.pop(); styles.pop(); notes.pop(); }
    const text = parts.join('');
    // No text, no block: the ids in it point at the next block, as an empty element's own id does.
    if (!text) { pendingAnchors = anchors.filter((a) => !a.id.startsWith(KEEP)).map((a) => a.id); return; }
    const held = segments.filter((s) => s.anchor !== undefined && s.anchor[0] !== '\u0000').map((s) => s.anchor!);
    pendingAnchors = [];
    const runs: Run[] = [];
    for (let i = 0; i < text.length; i++) {
      const last = runs[runs.length - 1];
      // Each reference is a run of its own (its own object), in one style.
      const same = i > 0 && notes[i - 1]?.note === notes[i]?.note && notes[i - 1]?.ref === notes[i]?.ref && !notes[i]?.image && !notes[i - 1]?.image;
      if (last && same && (last.style === styles[i] || notes[i]?.ref)) last.end = i + 1;
      else {
        const run: Run = { start: i, end: i + 1, style: styles[i] };
        if (notes[i]?.note !== undefined) run.note = notes[i]!.note;
        if (notes[i]?.ref) run.ref = notes[i]!.ref;
        if (notes[i]?.image) run.image = notes[i]!.image;
        runs.push(run);
      }
    }
    otherPage();
    const base = inline(onLine(c));
    const align = c.textAlign === 'left' ? (c.direction === 'rtl' ? 'end' : 'start') : c.textAlign === 'right' ? (c.direction === 'rtl' ? 'start' : 'end') : c.textAlign;
    const format: BlockFormat = {
      base,
      lineHeight: lineHeightPx(c),
      indent: c.textIndent,
      marginBefore: collapse(pendingMargins),
      marginBeforeOwn: collapse(pendingTops),
      marginAfter: 0,
      insetLeft: insets.left,
      insetRight: insets.right,
      align,
      breakBefore: pendingBreak,
      columnBreak: pendingColumn || undefined,
      keepWithNext: c.breakAfter === 'avoid' || undefined,
      breakInsideAvoid: avoidGroup,
      orphans: c.orphans,
      widows: c.widows,
      lineBreaking: c.lineBreaking,
      ...(c.hyphens !== 'manual' ? { hyphens: c.hyphens } : {}),
      ...pendingMarker,
    };
    if (pendingCounts) format.counters = pendingCounts;
    if (c.hidden) format.hidden = true;
    if (c.lineMin) format.lineMin = c.lineMin;
    if (c.lineFit) format.lineFit = 'factor' in c.lineFit ? c.lineFit.factor * c.fontSize : c.lineFit.px;
    if (c.lineStep) format.lineStep = c.lineStep;
    if (c.lineSnap && c.grid && !c.hidden) { const step = lineHeightPx(c.grid); if (step > 0) { let g = grids.get(c.grid); if (!g) grids.set(c.grid, g = { step, base: inline(onLine(c.grid)) }); format.grid = g; } }
    if (c.textJustify === 'inter-character') format.letterFill = true;
    if (c.alignLast === 'justify') format.fillLast = true;
    if (c.alignLast === 'center' && align !== 'center') format.centerLast = true;
    if (c.kashida !== 'none') format.kashida = c.kashida;
    if (c.wideLetters) format.wideLetters = true;
    if (c.opening) format.opening = c.opening;
    if (c.wordMin !== null) format.spaceMin = c.wordMin;
    if (c.lastMin) format.lastMin = c.lastMin;
    if (c.wordMax && c.letterMax) format.spaceMax = { word: c.wordMax, letter: c.letterMax };
    if (c.hanging && c.hangPart) format.hanging = { ...(c.hanging.includes('first') ? { first: true as const } : {}), ...(c.hanging.includes('last') ? { last: true as const } : {}), ...(c.hanging.includes('force-end') ? { end: true as const } : {}), part: c.hangPart };
    if (c.autospace !== 'none' || c.hangEnd || c.breakAll || c.breakAnywhere) {
      format.eastern = { ...(c.autospace === 'alpha' || c.autospace === 'both' ? { alpha: true as const } : {}), ...(c.autospace === 'digits' || c.autospace === 'both' ? { digits: true as const } : {}), ...(c.hangEnd ? { hang: true as const } : {}), ...(c.breakAll ? { anyLetter: true as const } : {}), ...(c.breakAnywhere ? { anywhere: true as const } : {}) };
    }
    if (c.breakWords) format.breakWords = true;
    if (c.uncounted) format.uncounted = true;
    if (c.mirror) format.mirror = true;
    if (c.hyphenLines || c.hyphenZone || !c.hyphenCaps) format.hyphenLimit = { ...(c.hyphenLines ? { lines: c.hyphenLines } : {}), ...(c.hyphenZone ? { zone: c.hyphenZone } : {}), ...(c.hyphenCaps ? {} : { caps: false as const }) };
    if (c.tabStops.length) format.tabStops = c.tabStops;
    if (c.tabSize !== null && c.tabSize !== 48) format.tabSize = c.tabSize;
    if (box) format.box = box;
    if (currentPage !== undefined && currentNote === undefined) format.pageName = currentPage;
    if (currentNote !== undefined && currentRun) format.noteRun = currentRun;
    if (currentNote !== undefined && currentArea) format.noteArea = currentArea;
    if (pendingNumber !== undefined && currentNote === undefined) { format.pageNumber = pendingNumber; pendingNumber = undefined; }
    // A footnote's blocks set no strings: running heads follow the text.
    if (pendingStrings.length && currentNote === undefined) { format.stringSet = pendingStrings.map((x) => x.set); pendingStrings = []; }
    pendingMargins = [];
    pendingTops = [];
    pendingBreak = undefined;
    pendingColumn = false;
    pendingMarker = undefined;
    pendingCounts = undefined;
    const block: Omit<Block, 'id' | 'version'> = { type: tag, text, dir: c.direction, runs, format };
    if (currentCell && currentNote === undefined) block.cell = currentCell;
    if (currentMulticol && currentNote === undefined) block.multicol = currentMulticol;
    if (currentCaption && currentNote === undefined) block.caption = currentCaption;
    if (src) {
      // The tree and the node are not enumerable: blocks still compare and print as data.
      const s = { kind: src.kind, ...(src.from !== undefined ? { from: src.from, to: src.to } : {}) } as BlockSource;
      Object.defineProperties(s, { tree: { value: tree }, node: { value: src.node }, text: { value: text }, ids: { value: held }, dir: { value: c.direction } });
      block.source = s;
      // Text straight in an element that holds more (an item with a list in it): the first has the element's.
      const id = blockIdOf((src.node as HtmlNode).attrs?.find((a) => a.name === BLOCK_ID)?.value);
      const told = segments.slice(segments.length - [...segments].reverse().findIndex((s) => s.text.trim() !== '')).find((s) => s.end)?.end;
      if (told && currentRunning === undefined) block.end = told;
      const end = blockEndOf((src.node as HtmlNode).attrs);
      if ((id !== undefined || end) && currentRunning === undefined && (src.kind === 'element' || (src.kind === 'range' && (src.node as HtmlNode).tagName !== 'body' && !begun.has(src.node)))) { if (id !== undefined) block.blockId = id; if (end) block.end = end; }
      if (id !== undefined || end) begun.add(src.node);
      // What is between two paragraphs that may be one.
      // One in text of the end's own kind goes with it.
      if (block.end && [...trail].some((k) => k !== block.end!.kind)) block.end = { ...block.end, space: true };
      if (lead.size && spaceAfter?.end && [...lead].some((k) => k !== spaceAfter!.end!.kind) && spaceAfter.note === (currentNote ?? undefined)) spaceAfter.end = { ...spaceAfter.end, space: true };
      tree.sources.push(s);
    }
    if (currentNote !== undefined) block.note = currentNote; else if (currentEnd !== undefined) block.endnote = currentEnd;
    if (anchors.length) block.anchors = anchors.map((a) => ({ id: a.id, offset: Math.min(a.offset, text.length) }));
    blocks.push(block);
    spaceAfter = currentRunning === undefined ? block : null;
    lastBlock = block;
    if (currentNote === undefined && pendingFloats.length) {
      // The notes of the block's `float: footnote` elements, right after it, out of the flow.
      const floats = pendingFloats;
      pendingFloats = [];
      for (const f of floats) {
        currentNote = f.id;
        currentRun = f.c.noteRun;
        currentArea = f.c.noteArea;
        emit(f.segs, f.c, { left: 0, right: 0 }, 'p', { node: f.node, kind: 'float' });
        currentNote = undefined;
      }
      lastBlock = block;
    }
  }

  function collectInline(node: Element | string, c: Computed, out: Seg[], note?: string, wrap?: readonly Wrap[]) {
    if (typeof node === 'string') { out.push({ text: node, style: inline(c, wrap), ...(note ? { note } : {}), ...(c.whiteSpace === 'pre' ? { tabs: true } : {}) }); return; }
    now = node.src;
    if (node.attrs.id) out.push({ text: '', style: inline(c), anchor: node.attrs.id });
    // A footnote call: a link to a footnote, with or without role="doc-noteref" (DPUB-ARIA).
    // Which links are calls is known only at the end; `!` marks the ones that say so.
    if (node.tag === 'a' && node.attrs.href?.startsWith('#') && node.attrs.href.length > 1) note = (node.attrs.role === 'doc-noteref' ? '!' : '') + node.attrs.href.slice(1);
    if (node.tag === 'br') { out.push({ text: '\n', style: { ...inline(c), key: '\u0000br' }, own: inline(c, wrap) }); return; }
    let cc = cascade.compute(node, c);
    if (cc.display === 'none') { keep(node, c, out); return; }
    // A comment on a place, and on no text.
    if (node.tag === 'span' && node.attrs['aria-details']?.trim() && node.children.every((x) => typeof x === 'string' && !x)) { for (const id of node.attrs['aria-details'].trim().split(/\s+/)) out.push({ text: '', style: inline(c), anchor: POINT + id }); return; }
    if (node.tag === 'img') { out.push(imageSeg(node, cc, note, wrap)); return; }
    if (node.tag === 'math') { out.push({ text: '\ufffc', style: inline(cc, wrap), image: mathImage(readMath(node.src as MathNode, (what) => bump(`${what} in an equation (not in the format)`)), node.src), ...(note ? { note } : {}) }); return; }
    // Tabs: the element that keeps them is written around each anew, and is no part of the text's look.
    if (cc.whiteSpace === 'pre' && c.whiteSpace !== 'pre') {
      if (!/^\t+$/.test(textOf(node))) bump('white-space: pre around more than tabs (not in the format)');
      else if (node.tag === 'span' && node.children.length === 1 && typeof node.children[0] === 'string') {
        // A marker's color and a raise around it are seen on the tab too.
        cc = carried(cc, c);
        const plain = inline(cc).key === inline(c).key;
        if (plain && tree.tabClass === undefined && node.attrs.class && Object.keys(node.attrs).length === 1) tree.tabClass = node.attrs.class;
        out.push({ text: node.children[0] as string, style: inline(cc, plain || node.attrs.class === undefined ? wrap : [...(wrap ?? []), wrapOf(node)]), tabs: true, ...(note ? { note } : {}) });
        return;
      }
    }
    // A reading above the text: of each part of it, what follows it.
    if (node.tag === 'ruby') {
      let base: (Element | string)[] = [];
      const flush = (as?: readonly Wrap[]) => { for (const ch of base) collectInline(ch, cc, out, note, as); base = []; };
      for (const ch of node.children) {
        if (typeof ch === 'string' || (ch.tag !== 'rt' && ch.tag !== 'rp')) { base.push(ch); continue; }
        const text = ch.tag === 'rt' ? textOf(ch).replace(/\s+/g, ' ').trim() : '';
        if (!text) continue;
        const was = readingOf(out[out.length - 1]?.style);
        flush([...(wrap ?? []), { ...wrapOf(node), reading: { text, ...(was?.text === text && !was.nth ? { nth: 1 as const } : {}) } }]);
      }
      flush(wrap);
      return;
    }
    // What was changed in the look of the text stands around it by itself, whatever else its element says.
    const mine = wrapOf(node), ended = /^(ins|del)$/.test(node.tag) && node.attrs['data-pagehtml-end'] === 'true';
    // The end of a paragraph is said on the paragraph in the document, and so it is written.
    if (ended) mine.attrs = mine.attrs.filter((a) => a.name !== 'data-pagehtml-end');
    if (cascade.hides(node)) mine.hidden = true;
    const was = mine.attrs.some((x) => isWasAttr(x.name)) ? splitWas(mine) : undefined;
    const own = [...(wrap ?? []), ...(was ?? [mine])];
    if (cc.content !== 'normal' && cc.content !== 'none') {
      // A field: its text, as last written, is replaced after layout.
      let ref: NonNullable<Run['ref']> | null = parseField(cc.content, node.tag === 'a' ? node.attrs.href : undefined);
      if (ref?.what === 'count') {
        const name = ref.target, more = cc.counterIncrement.find((o) => o.name === name), set = cc.counterSet.find((o) => o.name === name);
        if (currentRunning !== undefined || cc.counterIncrement.length + cc.counterSet.length > 1 || (more && more.n !== 1)) { bump('content: counter() (not in the format)'); ref = null; } else ref = { ...ref, ...(set ? { set: set.n } : more ? {} : { same: true as const }) };
      }
      // A named string is of a page: only what stands on every page says one. In the text it stays what was written.
      if (ref?.what === 'string' && currentRunning === undefined) bump('content: string() out of a running element (not in the format)');
      if (ref) {
        const daf = ref.style === 'pagehtml-daf' && ref.what !== 'text' && ref.what !== 'string', said = textOf(node);
        // The space of a leaf's number is a part of it, also where an edit cut the number there.
        const text = (daf ? said.replace(/^[ \t\n\r\f]+|[ \t\n\r\f]+$/g, '').replace(/\s+/g, '\u00a0') : said.replace(/\s+/g, ' ').trim()) || '0';
        own[own.length - 1].ref = true;
        const ids = (n: Element) => { for (const x of n.children) if (typeof x !== 'string') { if (x.attrs.id) out.push({ text: '', style: inline(c), anchor: x.attrs.id }); ids(x); } };
        ids(node);
        out.push({ text, style: inline(cc, own), ref });
      } else if (parseField(cc.content, '#x')?.what === 'count') for (const ch of node.children) collectInline(ch, cc, out, note, own);
      else { bump(`content: ${cc.content.split('(')[0]} on an element (not in the format)`); keep(node, c, out); }
      return;
    }
    cc = carried(cc, c);
    if (cc.float === 'footnote') {
      // GCPM 3: the element leaves the line for a note at the foot of its page. The call is
      // its number, drawn as a sup there; the note starts with the number and a dot.
      if (currentNote !== undefined) { bump('float: footnote inside a footnote'); return; }
      const n = ++floatNotes;
      const id = `pp-footnote-${n}`;
      const call = cascade.compute({ tag: 'sup', attrs: {}, parent: node.parent, prev: null, children: [] }, c);
      out.push({ text: String(n), style: inline(call, wrap), note: '!' + id });
      const segs: Seg[] = [{ text: `${n}. `, style: inline(cc) }];
      for (const ch of node.children) collectInline(ch, cc, segs);
      pendingFloats.push({ id, segs, c: cc, node: node.src });
      return;
    }
    for (const ch of node.children) collectInline(ch, cc, out, note, own);
    if (ended) out.push({ text: '', style: inline(cc, own), end: { kind: node.tag as BlockEnd['kind'], author: node.attrs['data-pagehtml-author'] ?? '', time: node.attrs.datetime ?? '' } });
  }

  /**
   * An image: U+FFFC in the text, as CSS Text treats an atomic inline (a break before it and
   * after it), with the image on its run. Its node is kept for the writer. PNG, JPEG and SVG in
   * data: only; anything else takes its place and size, and is not drawn.
   */
  function imageSeg(node: Element, cc: Computed, note?: string, wrap?: readonly Wrap[]): Seg {
    const src = node.attrs.src ?? '';
    const info = src.startsWith('data:') ? imageInfo(src) : { mime: '', width: 0, height: 0 };
    if (!src.startsWith('data:')) bump('img without data: (not in the format)');
    else if (info.mime !== 'image/png' && info.mime !== 'image/jpeg' && info.mime !== 'image/svg+xml') bump(`img ${info.mime || 'of unknown type'} (not in the format)`);
    else if (!info.width || !info.height) bump('img whose size cannot be read');
    else if (info.mime === 'image/svg+xml') for (const what of readSvg(src)?.lost ?? []) bump(`${what} in a drawing (not in the format)`);
    // The attributes width and height are presentational hints in px (HTML, "Rendering"), below any CSS.
    // `height: auto` is a height of CSS too, and the hint does not count under it.
    const hint = (side: 'width' | 'height') => { const a = node.attrs[side]?.trim(); return a && /^\d+(\.\d+)?$/.test(a) && !cascade.declared(node).some((d) => d.property === side) ? +a : null; };
    const image: InlineImage = {
      src, mime: info.mime, naturalWidth: info.width, naturalHeight: info.height,
      width: cc.width ?? hint('width'),
      height: cc.height ?? hint('height'),
      maxWidth: cc.maxWidth, maxHeight: cc.maxHeight,
      ...(cc.aspectRatio ? { aspectRatio: cc.aspectRatio } : {}),
      fitPage: !cc.absolute,
      ...placeOf(cc, info),
    };
    if (/^(left|right)$/.test(cc.float) && currentNote !== undefined) { bump('float in a note (not in the format)'); delete image.float; delete image.both; }
    if (image.place && currentNote !== undefined) { bump('position: absolute in a note (not in the format)'); delete image.place; }
    Object.defineProperty(image, 'node', { value: node.src });
    const seg: Seg = { text: '\ufffc', style: inline(cc, wrap), image };
    if (note) seg.note = note;
    return seg;
  }

  /** The comments of the reviewers: no page shows them. */
  const isAside = (n: Element | string): boolean => typeof n !== 'string' && isReviewRegion(n);
  function readReview(el: Element) {
    if (el.attrs.hidden === undefined) bump('comments that are not hidden');
    for (const x of el.children) if (typeof x !== 'string' && isComment(x)) readComment(x);
  }
  function readComment(el: Element) {
    const node = (x: Element | string): SaidNode | string => (typeof x === 'string' ? x : { tag: x.tag, attr: (k) => x.attrs[k], children: x.children.map(node) });
    const said = (n: Element) => { const lines = saidLines(n.children.filter((x) => typeof x === 'string' || !isComment(x)).map(node)); return { author: n.attrs['data-pagehtml-author'] ?? '', time: n.attrs['data-pagehtml-time'] ?? '', text: saidText(lines), ...(plainLines(lines) ? {} : { lines }) }; };
    if (!el.attrs.id) { bump('comment without an id'); return; }
    (tree.comments ??= new Map()).set(el.attrs.id, { id: el.attrs.id, ...said(el), replies: (el.children.filter(isComment) as Element[]).map(said), ...(el.attrs['data-pagehtml-comment-done'] === 'true' ? { done: true as const } : {}) });
  }

  const isBlock = (n: Element | string, c: Computed) => { if (typeof n === 'string' || n.tag === 'br') return false; const cc = cascade.compute(n, c); return BLOCKISH.has(cc.display) || cc.running !== undefined; };

  function* walk(el: Element, parent: Computed | null, insets: { left: number; right: number }, counter: { n: number } | null): Steps<void> {
    now = el.src;
    const c = cascade.compute(el, parent);
    if (c.running !== undefined && currentRunning === undefined && !currentCell && currentNote === undefined) { yield* walkRunning(el, c); return; }
    if (c.display === 'none') return;
    if (el.tag === 'aside' && el.attrs.role === 'doc-footnote' && el.attrs.id && currentNote === undefined) {
      // A footnote: its blocks are out of the flow, so the margins and breaks around it
      // belong to the blocks before and after it, and its own start afresh.
      const saved = { pendingMargins, pendingTops, pendingBreak, pendingColumn, pendingMarker, pendingCounts, lastBlock };
      pendingMargins = []; pendingTops = []; pendingBreak = undefined; pendingColumn = false; pendingMarker = undefined; pendingCounts = undefined;
      currentNote = el.attrs.id;
      currentRun = c.noteRun;
      currentArea = c.noteArea;
      yield* walkInner(el, c, { left: 0, right: 0 }, counter);
      currentNote = undefined;
      ({ pendingMargins, pendingTops, pendingBreak, pendingColumn, pendingMarker, pendingCounts, lastBlock } = saved);
      return;
    }
    if (isEndnote(el) && el.attrs.id && currentNote === undefined && currentEnd === undefined && !currentCell && currentRunning === undefined) {
      // An endnote is in the flow, like any element around paragraphs.
      currentEnd = el.attrs.id;
      yield* walk(el, parent, insets, counter);
      currentEnd = undefined;
      return;
    }
    if (c.absolute && el.tag !== 'body' && el.tag !== 'table') {
      if (!currentCell && currentNote === undefined) { yield* walkFrame(el, c, insets); return; }
      bump(`position: absolute on ${el.tag} in a ${currentCell ? 'cell' : 'note'} (not in the format)`);
    } else if (floats(c)) {
      if (!currentCell && currentNote === undefined && currentRunning === undefined) { yield* walkFrame(el, c, insets); return; }
      bump(`float on ${el.tag} in a ${currentCell ? 'cell' : 'note or a running head'} (not in the format)`);
    }
    const savedPage = currentPage;
    if (c.page !== 'auto') currentPage = c.page;
    yield* walkInner(el, c, insets, counter);
    currentPage = savedPage;
  }

  /**
   * A running element (GCPM 3): its blocks are no part of the text.
   * The margins and the breaks around it are of the blocks before and after it, as a note's.
   */
  function* walkRunning(el: Element, c: Computed): Steps<void> {
    now = el.src;
    const saved = { pendingMargins, pendingTops, pendingBreak, pendingColumn, pendingMarker, pendingCounts, pendingNumber, pendingStrings, pendingAnchors, lastBlock, currentPage, currentMulticol };
    pendingMargins = []; pendingTops = []; pendingBreak = undefined; pendingColumn = false; pendingMarker = undefined; pendingCounts = undefined; pendingNumber = undefined; pendingStrings = []; pendingAnchors = []; lastBlock = null; currentPage = undefined; currentMulticol = undefined;
    const from = blocks.length, sources = tree.sources.length;
    currentRunning = c.running;
    yield* walkInner(el, { ...c, display: 'block' }, { left: 0, right: 0 }, null);
    currentRunning = undefined;
    const got = blocks.splice(from);
    tree.sources.length = sources;
    for (const b of got) { if (b.note !== undefined) bump('a note in a running element (not in the format)'); delete b.note; for (const r of b.runs ?? []) if (r.note !== undefined) { delete r.note; } if (b.format) { delete b.format.breakBefore; delete b.format.pageName; } }
    if (running[c.running!]) bump(`position: running(${c.running}) more than once (the first is used)`);
    else running[c.running!] = got;
    ({ pendingMargins, pendingTops, pendingBreak, pendingColumn, pendingMarker, pendingCounts, pendingNumber, pendingStrings, pendingAnchors, lastBlock, currentPage, currentMulticol } = saved);
  }
  /** What the running elements hold, and the one the walk is in. */
  const running: Record<string, Omit<Block, 'id' | 'version'>[]> = {};
  let currentRunning: string | undefined;

  /** The cell the walk is in, and the tables read so far. */
  let currentCell: CellPos | undefined;
  /** The element with columns the walk is in, and how many were read. */
  let currentMulticol: MultiCol | undefined;
  /** The caption the walk is in, of a table that stands in the text. */
  let currentCaption: Caption | undefined;
  let multicolCount = 0;
  let tableCount = 0;

  const floats = (c: Computed): c is Computed & { float: 'left' | 'right' } => c.float === 'left' || c.float === 'right';
  /** What a table or a box that floats has of its place: its margins are its own, and collapse with none (CSS 2.1 §8.3.1). */
  const floating = (c: Computed & { float: 'left' | 'right' }, over: number[]): Partial<TablePos> => ({
    float: c.float, marginBefore: c.marginTop, marginAfter: c.marginBottom, ...(collapse(over) ? { above: collapse(over) } : {}),
    ...(c.marginLeft || c.marginRight || c.marginLeftPct || c.marginRightPct ? { floatMargin: { left: c.marginLeftPct ? { pct: c.marginLeftPct, px: c.marginLeft } : c.marginLeft, right: c.marginRightPct ? { pct: c.marginRightPct, px: c.marginRight } : c.marginRight } } : {}),
    ...(c.shapeTop > 0 ? { shapeTop: c.shapeTop } : {}), ...(c.shapeSides ? { shapeSides: c.shapeSides } : {}), ...(c.wrapBoth ? { both: true as const } : {}), ...(c.openTop ? { openTop: true as const } : {}),
  });

  /** A box of paragraphs that floats or is put on the page ("על הדף"): to the layout, a table of one cell. */
  function* walkFrame(el: Element, c: Computed, insets: { left: number; right: number }): Steps<void> {
    now = el.src;
    const { width: bw, border } = borders(c), side = c.paddingLeft + c.paddingRight + bw.left + bw.right;
    // One of a run of boxes is as high as it says: what is over goes on in the next.
    const fixed = c.height !== null && (c.clip || (c.absolute && c.flow)) ? c.height : null;
    const table: TablePos = {
      id: tableCount++, dir: c.direction, placeDir: c.direction, spacing: [0, 0], insetLeft: insets.left, insetRight: insets.right,
      rows: 1, cols: 1, headRows: 0, cells: [], frame: true, marginBefore: 0, marginAfter: 0,
      ...(c.absolute ? { place: { x: c.placeX, y: c.placeY, z: c.zIndex }, ...(c.rotate % 360 ? { rotate: ((c.rotate % 360) + 360) % 360 } : {}) } : floats(c) ? floating(c, pendingMargins) : {}),
      ...(c.minHeight || fixed !== null ? { rowMin: [(fixed !== null ? Math.max(fixed, c.minHeight) : c.minHeight) + c.paddingTop + c.paddingBottom + bw.top + bw.bottom] } : {}), ...(fixed !== null ? { clip: true as const } : {}), ...(fixed !== null && c.absolute && c.flow ? { flow: c.flow } : {}),
      ...(c.width !== null ? { fixed: { width: typeof c.width === 'number' ? c.width + side : c.width, margins: 0, ...(typeof c.width !== 'number' && side ? { added: side } : {}), cols: [null] } } : {}),
    };
    otherPage();
    // One on the page is no part of the text around it: what waits, waits for the block after it.
    const wait = c.absolute ? { pendingBreak, pendingColumn, pendingCounts, pendingNumber, pendingStrings, pendingAnchors } : undefined;
    if (wait) { pendingColumn = false; pendingCounts = undefined; pendingNumber = undefined; pendingStrings = []; pendingAnchors = []; } else if (pendingBreak) table.breakBefore = pendingBreak;
    pendingBreak = undefined;
    const cell: CellPos = {
      table, row: 0, col: 0, rowSpan: 1, colSpan: 1, align: c.alignContent === 'center' ? 'middle' : c.alignContent === 'end' ? 'bottom' : 'top',
      paddingTop: c.paddingTop + bw.top, paddingBottom: c.paddingBottom + bw.bottom, paddingLeft: c.paddingLeft + bw.left, paddingRight: c.paddingRight + bw.right,
      ...(border ? { border } : {}), ...(/^(transparent|none)$/i.test(c.backgroundColor) ? {} : { background: c.backgroundColor }),
    };
    table.cells.push(cell);
    cellSource.set(cell, el.src);
    const saved = { pendingMargins, pendingTops, pendingMarker, currentCell, currentMulticol, lastBlock };
    pendingMargins = []; pendingTops = []; pendingMarker = undefined; currentCell = cell; lastBlock = null;
    const before = blocks.length;
    frameStyle = { ...c, marginTop: 0, marginBottom: 0, marginLeft: 0, marginRight: 0, paddingTop: 0, paddingBottom: 0, paddingLeft: cell.paddingLeft, paddingRight: cell.paddingRight, borderTop: INITIAL.borderTop, borderRight: INITIAL.borderTop, borderBottom: INITIAL.borderTop, borderLeft: INITIAL.borderTop, backgroundColor: 'transparent', breakBefore: 'auto', breakAfter: 'auto' };
    yield* walkInner(el, frameStyle, { left: 0, right: 0 }, null);
    const last = lastIn(before);
    if (last?.format && last.cell === cell) last.format.marginAfter = collapse(pendingMargins);
    ({ pendingMargins, pendingTops, pendingMarker, currentCell, currentMulticol, lastBlock } = saved);
    if (wait) ({ pendingBreak, pendingColumn, pendingCounts, pendingNumber, pendingStrings, pendingAnchors } = wait);
  }
  /** The style of the box the walk is at: its borders and its padding are its cell's. */
  let frameStyle: Computed | undefined;

  /**
   * A table: its rows in order (thead first, tfoot last, as HTML
   * renders them), each cell at the first free column of its row (HTML, "forming a table").
   * A cell's content is a block formatting context: margins do not collapse through it, so
   * its first block keeps its margin-top, and the last block its margin-bottom.
   */
  function* walkTable(el: Element, c: Computed, insets: { left: number; right: number }, placeDir: 'rtl' | 'ltr'): Steps<void> {
    now = el.src;
    const beside = floats(c) && !currentCell && currentNote === undefined && currentRunning === undefined, around = { pendingMargins, pendingTops };
    if (floats(c) && !beside) bump('float on a table in a cell, a note or a running head (not in the format)');
    if (beside) { pendingMargins = []; pendingTops = []; }
    pendingMargins.push(c.marginTop);
    pendingTops.push(c.marginTop);
    forcedBreak(c.breakBefore);
    if (el.attrs.id) pendingAnchors.push(el.attrs.id);
    const opensAvoid = !currentCell && opened(c);
    // Its caption stands in the table's box (CSS 2.1 §17.4.1): it does not collapse with what is around the table.
    const caption = el.children.find((x): x is Element => typeof x !== 'string' && x.tag === 'caption' && cascade.compute(x, c).display !== 'none'), said = caption && cascade.compute(caption, c);
    if (caption && beside) bump('caption on a table that floats (it stands in the text)');
    const captioned = function* (side: Caption['side']): Steps<void> {
      if (!caption || !said || said.captionSide !== side) return;
      const from = blocks.length, inText = !beside && !currentCell && currentNote === undefined && currentRunning === undefined;
      if (inText) currentCaption = { side };
      yield* walkInner(caption, side === 'top' ? { ...said, marginTop: 0 } : said, { left: insets.left + (inText ? 0 : c.marginLeft), right: insets.right + (inText ? 0 : c.marginRight) }, null);
      currentCaption = undefined;
      const mine = blocks.slice(from).filter((b) => b.note === undefined && b.format);
      // It stays with its table, and one of several paragraphs is whole.
      for (const [n, b] of mine.entries()) if (side === 'top' || n < mine.length - 1) b.format!.keepWithNext = true;
    };
    if (said?.captionSide === 'top') { pendingMargins = [collapse(pendingMargins) + said.marginTop]; pendingTops = [c.marginTop + said.marginTop]; yield* captioned('top'); }
    const table: TablePos = {
      id: tableCount++, dir: c.direction, placeDir, spacing: c.collapse ? [0, 0] : c.borderSpacing,
      insetLeft: insets.left + c.marginLeft, insetRight: insets.right + c.marginRight,
      rows: 0, cols: 0, headRows: 0, cells: [], marginBefore: collapse(pendingMargins), marginAfter: c.marginBottom,
    };
    if (avoidGroup !== undefined && !currentCell) table.whole = true;
    if (beside && floats(c)) Object.assign(table, floating(c, around.pendingMargins), { insetLeft: insets.left, insetRight: insets.right });
    else if (c.marginLeftPct || c.marginRightPct) bump('a margin in percent on a table that does not float (not in the format)');
    if (c.tableFit) table.fit = c.tableFit;
    if (c.marginLeftAuto && !beside) table.autoLeft = true;
    if (c.marginRightAuto && !beside) table.autoRight = true;
    if (c.width !== null && c.tableLayout !== 'fixed') bump('width on a table without table-layout: fixed');
    if (c.width === null && c.tableLayout === 'fixed') bump('table-layout: fixed without a width');
    const colWidths: NonNullable<TablePos['fixed']>['cols'] = [];
    const addCol = (col: Element, parent: Computed) => {
      const w = cascade.compute(col, parent).width;
      const attrs = ((col.src as HtmlNode | undefined)?.attrs ?? []).filter((a) => a.name !== 'span') as Wrap['attrs'];
      for (let k = Math.min(1000, Math.max(1, +(col.attrs.span ?? 1) || 1)); k > 0; k--) { colWidths.push(typeof w === 'object' && w ? { pct: w.pct } : w); colEls.push({ attrs }); }
    };
    if (!currentCell) otherPage();
    if (pendingBreak) table.breakBefore = pendingBreak;
    if (currentCell) table.parent = currentCell;
    const way = turnOf(c.writingMode);
    if (way && !beside && !currentCell && currentNote === undefined && currentRunning === undefined && !currentMulticol) table.turn = way;
    else if (way) bump(`writing-mode on a table ${beside ? 'that floats' : currentCell ? 'in a cell' : currentMulticol ? 'in columns' : 'in a note or a running head'} (not in the format)`);
    pendingMargins = []; pendingTops = []; pendingBreak = undefined;
    const rows: { el: Element; c: Computed; group: Computed; groupEl?: Element }[] = [];
    const colEls: { attrs: Wrap['attrs'] }[] = [], lead: unknown[] = [];
    const head: typeof rows = [], foot: typeof rows = [];
    for (const ch of el.children) {
      if (typeof ch === 'string') continue;
      const cc = cascade.compute(ch, c);
      if (cc.display === 'none') continue;
      if (ch.tag === 'tr') rows.push({ el: ch, c: cc, group: c });
      else if (ch.tag === 'thead' || ch.tag === 'tbody' || ch.tag === 'tfoot') {
        const into = ch.tag === 'thead' ? head : ch.tag === 'tfoot' ? foot : rows;
        for (const tr of ch.children) if (typeof tr !== 'string' && tr.tag === 'tr') { const tc = cascade.compute(tr, cc); if (tc.display !== 'none') into.push({ el: tr, c: tc, group: cc, groupEl: ch }); }
      } else if (ch.tag === 'col') addCol(ch, c);
      else if (ch.tag === 'colgroup') {
        const cols = ch.children.filter((x): x is Element => typeof x !== 'string' && x.tag === 'col');
        if (cols.length) for (const col of cols) addCol(col, cc); else addCol(ch, c);
      } else if (ch !== caption) { lead.push(ch.src); bump(`element ${ch.tag} in a table (not in the format)`); }
    }
    const all = [...head, ...rows, ...foot], shared = c.collapse ? sharedLines(all.map((r) => r.el.children.filter((td): td is Element => typeof td !== 'string' && (td.tag === 'td' || td.tag === 'th')).map((td) => ({ td, c: cascade.compute(td, r.c) })).filter((x) => x.c.display !== 'none')), c) : undefined;
    if (shared) table.collapsed = true;
    if ([el, ...all.flatMap((r) => [r.el, ...r.el.children])].some((x) => typeof x !== 'string' && Object.keys(x.attrs).some((a) => a === 'data-pagehtml-change' || isWasAttr(a))) || colEls.some((c) => c.attrs.some((a) => isWasAttr(a.name)))) table.reviewed = true;
    const taken: boolean[][] = all.map(() => []);
    for (const [r, row] of all.entries()) {
      let col = 0;
      for (const td of row.el.children) {
        if (typeof td === 'string' || (td.tag !== 'td' && td.tag !== 'th')) continue;
        const cc = cascade.compute(td, row.c);
        if (cc.display === 'none') continue;
        if (cc.width !== null) bump(`width on ${td.tag}`);
        while (taken[r][col]) col++;
        const span = (a: string | undefined, none: number) => { const n = a && /^\d+$/.test(a.trim()) ? +a : 1; return n === 0 ? none : Math.max(1, n); };
        const colSpan = Math.min(span(td.attrs.colspan, 1), 1000);
        // rowspan="0" reaches the end of its row group (HTML); here, of the table.
        const rowSpan = Math.min(span(td.attrs.rowspan, all.length - r), all.length - r);
        for (let y = r; y < r + rowSpan; y++) for (let x = col; x < col + colSpan; x++) taken[y][x] = true;
        // vertical-align: the cell's own, else its row's, else its row group's (the UA's middle).
        const raw = [cc.verticalAlignRaw, row.c.verticalAlignRaw, row.group.verticalAlignRaw].find((v) => v && v !== 'inherit') ?? 'baseline';
        const align = raw === 'top' || raw === 'middle' || raw === 'bottom' ? raw : 'baseline';
        // Borders: each takes its used width, at its side, as padding does.
        const { width: bw, border } = shared?.get(td) ?? borders(cc);
        const cell: CellPos = {
          table, row: r, col, rowSpan, colSpan, align,
          paddingTop: cc.paddingTop + bw.top, paddingBottom: cc.paddingBottom + bw.bottom, paddingLeft: cc.paddingLeft + bw.left, paddingRight: cc.paddingRight + bw.right,
        };
        // Lines on their side: the text sees the cell's padding from where it is.
        const turn = turnOf(cc.writingMode);
        if (turn && table.turn) { if (turn !== table.turn) bump('writing-mode on a cell of a table on its side (not in the format)'); }
        else if (turn && !holdsTable(td)) cell.turn = turn; else if (turn) bump('writing-mode on a cell with a table in it');
        else if (cc.writingMode && cc.writingMode !== 'horizontal-tb') bump(`writing-mode: ${cc.writingMode}`);
        const [startPad, endPad] = cell.turn === 90 ? [cell.paddingTop, cell.paddingBottom] : cell.turn ? [cell.paddingBottom, cell.paddingTop] : [cell.paddingLeft, cell.paddingRight];
        const byRow = rowsChange(all.slice(r, r + rowSpan).map((x) => x.el)), change = byRow === 'del' ? byRow : markOf(wrapOf(td))?.kind ?? byRow ?? currentCell?.change;
        if (change) cell.change = change;
        if (border) cell.border = border;
        if (cc.backgroundColor && !/^(transparent|none)$/i.test(cc.backgroundColor)) cell.background = cc.backgroundColor;
        table.cells.push(cell);
        cellSource.set(cell, td.src);
        const saved = { pendingMargins, pendingTops, pendingMarker, currentCell, lastBlock };
        pendingMargins = []; pendingTops = []; pendingMarker = undefined; currentCell = cell; lastBlock = null;
        const before = blocks.length;
        yield* walkInner(td, { ...cc, marginTop: 0, marginBottom: 0, marginLeft: 0, marginRight: 0, paddingLeft: startPad, paddingRight: endPad }, { left: 0, right: 0 }, null);
        // The margin-bottom of the cell's last block stays in the cell.
        const last = lastIn(before);
        if (last?.format && last.cell === cell) last.format.marginAfter = collapse(pendingMargins);
        ({ pendingMargins, pendingTops, pendingMarker, currentCell, lastBlock } = saved);
        col += colSpan;
      }
    }
    table.rows = all.length;
    tableSource.set(table, { el: el.src, cols: colEls, lead, rows: all.map((r) => ({ el: r.el.src, group: r.groupEl?.src })) });
    table.headRows = head.length;
    table.cols = Math.max(0, ...taken.map((t) => t.length));
    if (c.tableLayout === 'fixed' && c.width !== null) {
      table.cols = Math.max(table.cols, colWidths.length);
      table.fixed = { width: c.width, margins: c.marginLeft + c.marginRight, cols: Array.from({ length: table.cols }, (_, k) => colWidths[k] ?? null) };
    }
    if (table.cells.some((cell) => cell.rowSpan > 1 && all.slice(cell.row, cell.row + cell.rowSpan).some((row) => row.c.height))) bump('height on a row that a cell across rows is in');
    if (all.some((row) => row.c.height)) table.rowMin = all.map((row) => row.c.height ?? 0);
    if (all.some((row) => row.c.breakInside === 'auto')) table.rowCut = all.map((row) => row.c.breakInside === 'auto');
    if (beside) ({ pendingMargins, pendingTops } = around);
    else { pendingMargins = [c.marginBottom]; pendingTops = []; }
    if (said?.captionSide === 'bottom') {
      if (!beside) { pendingMargins = []; pendingTops = []; table.marginAfter = 0; }
      yield* captioned('bottom');
      if (!beside) pendingMargins = [collapse(pendingMargins) + c.marginBottom];
    }
    if (opensAvoid) avoidGroup = undefined;
    forcedBreak(c.breakAfter);
  }

  function* walkInner(el: Element, c: Computed, insets: { left: number; right: number }, counter: { n: number } | null): Steps<void> {
    now = el.src;
    yield;
    const blocksBefore = blocks.length;
    // A cell's borders are its table's to draw; any other element's are its own.
    const cellItself = el.tag === 'td' || el.tag === 'th' || c === frameStyle;
    if (c !== frameStyle && (c.marginLeftPct || c.marginRightPct)) bump('a margin in percent on what does not float (not in the format)');
    const sides = cellItself ? null : borders(c);
    const own = { left: insets.left + c.marginLeft + c.paddingLeft + (sides?.width.left ?? 0), right: insets.right + c.marginRight + c.paddingRight + (sides?.width.right ?? 0) };
    const background = !cellItself && /^(transparent|none)$/i.test(c.backgroundColor) ? undefined : cellItself ? undefined : c.backgroundColor;
    // The box draws the background, so the text in it has none of its own.
    if (c.backgroundColor !== 'transparent') c = { ...c, backgroundColor: 'transparent' };
    if (c.rise || c.outline) c = { ...c, rise: 0, outline: undefined };
    pendingMargins.push(c.marginTop);
    pendingTops.push(c.marginTop);
    const opensAvoid = opened(c);
    forcedBreak(c.breakBefore);
    if (el.attrs.id && el.tag !== 'body' && el.tag !== 'html') pendingAnchors.push(el.attrs.id);
    // Columns: the element's blocks go in its columns. Its margins
    // stay outside, its blocks' inside: it is a block formatting context.
    let mc: MultiCol | undefined;
    const mcFrom = blocks.length;
    if (c.columnCount && c.columnCount > 1) {
      if (currentMulticol || currentCell || currentNote !== undefined) bump('columns inside columns, a cell or a note');
      else {
        mc = { id: multicolCount++, count: Math.min(c.columnCount, 100), gap: c.columnGap ?? c.fontSize, dir: c.direction, insetLeft: own.left, insetRight: own.right, marginBefore: collapse(pendingMargins), marginAfter: c.marginBottom };
        if (c.columnWidths) { if (c.columnWidths.length === 2 * mc.count - 1) mc.widths = [...c.columnWidths]; else bump(`--pagehtml-column-widths for ${(c.columnWidths.length + 1) / 2} columns of ${mc.count}`); }
        if (borderWidth(c.columnRule)) mc.rule = { width: borderWidth(c.columnRule), color: /^currentcolor$/i.test(c.columnRule.color) ? c.color : c.columnRule.color, ...(drawnStyle(c.columnRule.style) ? { style: drawnStyle(c.columnRule.style) } : {}) };
        if (c.alignContent === 'space-between') mc.stretch = c.stretchMax === undefined ? c.fontSize / 2 : c.stretchMax ?? Infinity;
        otherPage();
        // The break stays on its first block too: the page's side (left, right) is found from it.
        if (pendingBreak) mc.breakBefore = pendingBreak;
        pendingMargins = []; pendingTops = [];
        currentMulticol = mc;
      }
    }
    if (c.stringSet !== 'none') {
      if (currentNote !== undefined) bump('string-set inside a footnote');
      else for (const set of parseStringSet(c.stringSet, bump)) pendingStrings.push({ owner: el, set });
    }
    if (c.display === 'list-item' && counter) {
      counter.n = el.attrs.value ? +el.attrs.value : counter.n + 1;
      pendingMarker = c.listStyleType === 'none' ? undefined : { marker: c.listStyleType === 'disc' ? '•' : `${formatCounter(counter.n, c.listStyleType, cascade.theme.clean)}.` };
    }
    if (c.whiteSpace === 'pre') bump('white-space: pre on a block (not in the format)');
    // Counters: what the element does to them, and the marker it writes of them.
    if (c.counterReset.length) {
      if (el.tag !== 'body') bump('counter-reset on an element other than body (not in the format)');
      else if (!part) tree.counters = new Map(c.counterReset.map((o) => [o.name, o.n]));
    }
    const mark = c.display === 'list-item' ? cascade.marker(el, c) : null;
    const parts = mark && mark.content !== 'normal' ? (mark.content === 'none' ? [] : parseMarker(mark.content)) : undefined;
    if (parts === null) bump(`content of ::marker: ${mark!.content}`);
    // The counter of the pages is the layout's.
    const numbered = c.counterSet.filter((o) => o.name === 'page').at(-1), sets = numbered ? c.counterSet.filter((o) => o.name !== 'page') : c.counterSet;
    if (numbered) { if (currentNote !== undefined) bump('counter-set: page in a note (not in the format)'); else if (numbered.n < 1) bump(`counter-set: page ${numbered.n} (not in the format)`); else pendingNumber = numbered.n; }
    if (parts || c.counterIncrement.length || sets.length) {
      const ops = [...c.counterIncrement, ...sets.map((o) => ({ ...o, set: true as const }))];
      const does: BlockCounters = { ops: [...(pendingCounts?.ops ?? []), ...ops], ...(parts ? { parts } : {}), ...(counter && c.display === 'list-item' ? { item: counter.n } : {}) };
      counters ??= part?.counters ?? new Counters(tree.counters, cascade.theme.clean);
      const said = markerOf(counters.next({ ...does, ops }));
      pendingCounts = parts || !pendingCounts?.parts ? does : { ...does, parts: pendingCounts.parts, item: pendingCounts.item };
      if (parts) pendingMarker = said;
    }
    if (mark && pendingMarker) {
      const s = inline(onLine({ ...mark, backgroundColor: 'transparent' }));
      if (s.key !== inline(onLine({ ...c, backgroundColor: 'transparent' })).key) pendingMarker = { ...pendingMarker, markerStyle: s };
    }
    if (pendingMarker && c.display === 'list-item' && c.listStylePosition === 'inside') pendingMarker = { ...pendingMarker, markerInside: true };
    const marked = c.display === 'list-item' ? pendingMarker : undefined;
    const childCounter = el.tag === 'ol' ? { n: el.attrs.start ? +el.attrs.start - 1 : 0 } : el.tag === 'ul' ? { n: 0 } : counter;
    const hasBlock = el.children.some((ch) => isBlock(ch, c) || isAside(ch) || (typeof ch !== 'string' && ch.tag === 'table'));
    // The format gives a box to an element of text; around blocks, only its room at the sides counts.
    if (hasBlock && (sides?.border || background) && el.tag !== 'html' && el.tag !== 'body') bump('border or background around blocks');
    if (!hasBlock) {
      const segs: Seg[] = [];
      for (const ch of el.children) collectInline(ch, c, segs);
      if (el.tag !== 'html' && el.tag !== 'head') {
        const box: BlockBox | undefined = !cellItself && (sides?.border || background || c.paddingTop || c.paddingBottom)
          ? { top: c.paddingTop + sides!.width.top, bottom: c.paddingBottom + sides!.width.bottom, left: c.paddingLeft + sides!.width.left, right: c.paddingRight + sides!.width.right, ...(sides!.border ? { border: sides!.border } : {}), ...(background ? { background } : {}) } : undefined;
        // A note whose text stands in its own element, of either kind.
        emit(segs, c, own, isEndnote(el) ? 'aside' : el.tag, { node: el.src, kind: 'element' }, box);
      }
    } else {
      // Inline content between block children becomes anonymous blocks (CSS 2.1 §9.2.1.1).
      let segs: Seg[] = [];
      // The children the anonymous block is made of, by their index among the node's children.
      let from = -1, to = -1;
      const flush = () => { if (segs.length) emit(segs, c, own, el.tag === 'li' && !isEndnote(el) ? 'li' : 'p', { node: el.src, kind: 'range', from, to }); segs = []; from = -1; };
      for (const [k, ch] of el.children.entries()) {
        if (typeof ch !== 'string' && ch.tag === 'table') {
          flush();
          const tc = cascade.compute(ch, c);
          if (tc.display !== 'none') yield* walkTable(ch, tc, own, c.direction);
          continue;
        }
        if (isAside(ch)) { flush(); readReview(ch as Element); continue; }
        if (isBlock(ch, c)) { flush(); yield* walk(ch as Element, c, own, childCounter); continue; }
        const i = el.srcIndex![k];
        if (from < 0) from = i;
        to = i + 1;
        collectInline(ch, c, segs);
      }
      flush();
    }
    // Nothing in it took its marker, which is not the next block's.
    if (marked && pendingMarker === marked) {
      pendingMarker = undefined;
      if (pendingCounts?.parts) { const { parts: _, item: _item, ...rest } = pendingCounts; pendingCounts = rest; }
      bump('an item with nothing in it (its marker is not drawn)');
    }
    if (opensAvoid) avoidGroup = undefined;
    if (mc) {
      // The margin-bottom of its last block stays inside it: of the last that is not a note, which stands out of it.
      const last = blocks.slice(mcFrom).reverse().find((b) => b.note === undefined);
      let end = last?.multicol === mc ? last.cell?.table : undefined;
      while (end?.parent) end = end.parent.table;
      if (end) end.marginAfter = collapse(pendingMargins);
      else if (last?.format && last.multicol === mc) last.format.marginAfter = collapse(pendingMargins);
      pendingMargins = []; pendingTops = [];
      currentMulticol = undefined;
    }
    pendingMargins.push(c.marginBottom);
    forcedBreak(c.breakAfter);
    // An element that made no block sets its strings where the next block starts; content() is its text, empty.
    for (const x of pendingStrings) if (x.owner === el) x.set = { name: x.set.name, parts: x.set.parts.map((pt) => ('content' in pt ? { text: '' } : pt)) };
    // One with no block in it (an empty heading) keeps nothing: the page may break between the block before it and it.
    if (c.breakAfter === 'avoid' && blocks.length > blocksBefore && lastBlock?.format) lastBlock.format.keepWithNext = true;
  }

  const body = root.children.find((c): c is Element => typeof c !== 'string' && c.tag === 'body') ?? root;
  yield* walk(body, htmlComputed, { left: 0, right: 0 }, null);
  yield;
  if (part) {
    for (const b of blocks) for (const r of b.runs ?? []) if (r.note?.startsWith('!')) r.note = r.note.slice(1);
    return { blocks, page: part.page, families, report, tree };
  }
  now = undefined;
  const twice = apartIds(blocks);
  for (let k = 0; k < twice; k++) bump(`${BLOCK_ID} used twice (the first keeps it)`);
  linkNotes(blocks, bump);
  linkRefs(blocks, bump);
  linkComments(blocks, tree, bump);
  yield;
  tree.look = new Look(cascade, root);
  // The page's margin box stops margins at the top of a page; the first block's are dropped there anyway.
  const page = readPageSetup(cascade, htmlComputed, inline, bump);
  if ([page.kinds, ...Object.values(page.named)].some(({ size: _s, ...k }) => Object.values(k).some((x) => (x as PageKind | undefined)?.lineNumbers))) page.body = inline(onLine(body === root ? htmlComputed : cascade.compute(body, htmlComputed)));
  if (Object.keys(running).length) page.running = running;
  for (const k of [page.kinds, ...Object.values(page.named)]) for (const x of [k.left, k.right, k.firstLeft, k.firstRight, k.openLeft, k.openRight, k.blankLeft, k.blankRight]) for (const b of x?.boxes ?? []) for (const p of b.parts) if ('element' in p && !running[p.element]) bump(`element(${p.element}) with no running element`);
  tree.page = page;
  // Only a file that embeds fonts of its own pays for decoding them.
  tree.ownFonts = ownCss.some((t) => t.includes('@font-face')) ? embeddedFonts(ownCss.join('\n')) : [];
  const all = new Map(cascade.report);
  for (const [k, n] of report) all.set(k, (all.get(k) ?? 0) + n);
  return { blocks, page, families, report: all, tree };
}

/** Text that points at a comment the file does not have. */
function linkComments(blocks: Omit<Block, 'id' | 'version'>[], tree: SourceTree, bump: (k: string) => void) {
  const used = new Set(blocks.flatMap((b) => [...(b.runs ?? []).flatMap((r) => commentsAt(r.style)), ...(b.anchors ?? []).filter((a) => a.id.startsWith(POINT)).map((a) => a.id.slice(POINT.length))]));
  for (const id of used) if (!tree.comments?.has(id)) bump('text that points at a missing comment');
  for (const id of tree.comments?.keys() ?? []) if (!used.has(id)) { bump('comment on no text'); (tree.loose ??= new Set()).add(id); }
  if (tree.comments) tree.commentsRead = JSON.stringify([...tree.comments.values()]);
}

/** A page reference to an id that is not in the file keeps the text it has, as plain text. */
function linkRefs(blocks: Omit<Block, 'id' | 'version'>[], bump: (k: string) => void) {
  const ids = new Set(blocks.flatMap((b) => (b.anchors ?? []).filter((a) => !isMark(a)).map((a) => a.id)));
  for (const b of blocks) for (const r of b.runs ?? []) {
    if (r.ref?.target && r.ref.what !== 'count' && r.ref.what !== 'string' && !ids.has(r.ref.target)) { bump('page reference to a missing target'); delete r.ref; }
  }
}

/**
 * Every call must find its note, and every note its call. A call to a note that is not in
 * the file is plain text; a note that nothing calls stays in the flow where it is. A link
 * that is not to a note is not a call.
 */
function linkNotes(blocks: Omit<Block, 'id' | 'version'>[], bump: (k: string) => void) {
  const notes = new Set(blocks.flatMap((b) => noteOf(b) ?? []));
  const called = new Set<string>();
  for (const b of blocks) {
    let dropped = false;
    for (const r of b.runs ?? []) {
      if (r.note === undefined) continue;
      const explicit = r.note.startsWith('!');
      if (explicit) r.note = r.note.slice(1);
      if (notes.has(r.note) && noteOf(b) === undefined) { called.add(r.note); continue; }
      if (notes.has(r.note)) bump('footnote call inside a footnote');
      else if (explicit) bump('footnote call to a missing note');
      delete r.note;
      dropped = true;
    }
    // A run that was apart only for its link joins its neighbours again.
    if (dropped && b.runs) b.runs = normalRuns(b.runs);
  }
  const orphan = new Set<string>();
  for (const b of blocks) if (b.note !== undefined && !called.has(b.note)) { orphan.add(b.note); delete b.note; }
  for (const _ of orphan) bump('footnote without a call');
  orphan.clear();
  for (const b of blocks) if (b.endnote !== undefined && !called.has(b.endnote)) { orphan.add(b.endnote); delete b.endnote; }
  for (const _ of orphan) bump('endnote without a call');
}

export interface Fragment {
  blocks: Omit<Block, 'id' | 'version'>[];
  report: Map<string, number>;
}

/**
 * A pasted piece of HTML, read as a file is: the same reader, the same report. `css` is the
 * stylesheet of the document it goes into. The fragment's own <style> and style attributes
 * count too, so what was pasted keeps its look where it says so, and whatever in them is
 * outside the format is in the report. HTML from Word's clipboard is meant to come through
 * the converter first, which knows what Word writes.
 */
export function fragmentOf(r: ReadResult): Fragment {
  return { blocks: r.blocks, report: r.report };
}
