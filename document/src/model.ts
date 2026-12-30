// The document model: a flat list of blocks, each with a stable id that survives edits,
// so layout knows which block changed and keeps everything else. A place in the text is
// (block id, UTF-16 offset in that block's text).
import type { BorderArt } from './borderart';
import type { BlockEnd } from './blockid';
import { letterKey, letterLook, LETTER_PROPS, linesOf, writeLines, type LetterLook } from './letters';
import type { MathEl } from './math';
import type { CounterStyle, Prefix, StringSet } from './page';

/** What a template may be called in a file (`pagehtml-template`). */
export const TEMPLATE_NAME = /^[a-z][a-z0-9-]{0,63}$/;

/** The element a block came from: p, h1–h6, li, td… (the spike's preset knows p and h1–h3). */
export type BlockType = string;

/** The computed style of a run of text, as the profile's CSS gives it. Interned: equal styles share one object. */
export interface InlineStyle extends LetterLook {
  key: string;
  fontFamily: string[];
  fontSize: number;
  fontWeight: number;
  fontStyle: 'normal' | 'italic';
  /** `none`: the font's kerning is off. Missing: on (the spike's preset). */
  fontKerning?: 'auto' | 'none';
  /** `letter-spacing` in px, after every grapheme cluster. Missing: none. */
  letterSpacing?: number;
  lang: string;
  verticalAlign: 'baseline' | 'super' | 'sub';
  /** Line height in px. */
  lineHeight: number;
  /** The lines drawn with it, as `writeLines` puts them (letters.ts), or `none`. */
  textDecoration: string;
  color: string;
  backgroundColor: string;
  /**
   * The inline elements around the text in the file, outermost first: the writer
   * puts text back in them, so it stays tied to their classes. Two runs of one look in
   * different elements have two style objects with one key. Not enumerable.
   */
  wrap?: readonly Wrap[];
}

/** An inline element around text, without its id (an anchor holds that). */
export interface Wrap {
  tag: string;
  attrs: readonly { name: string; value: string; prefix?: string }[];
  /** A page reference: its content is a counter. */
  ref?: true;
  /** It hides its text, which is shown to whoever edits (ReadOptions.hidden). */
  hidden?: true;
  /** What is read above its text (`ruby`). `nth`: the one before it says the same, and is another. */
  reading?: { text: string; nth?: 1 };
}

export const wrapKey = (w: readonly Wrap[] | undefined) => (w?.length ? w.map((x) => `<${x.tag}${x.attrs.map((a) => ` ${a.prefix ?? ''}:${a.name}=${JSON.stringify(a.value)}`).join('')}>${x.reading ? `\u0002${x.reading.text}\u0002${x.reading.nth ?? ''}` : ''}`).join('') : '');

/** What makes two style objects one: the look, and the elements it stands in. */
export const styleId = (s: InlineStyle) => { const w = wrapKey(s.wrap); return w ? `${s.key}\u0001${w}` : s.key; };

/**
 * The lines drawn with text: its own, and those of text a reviewer put in (`ins`, a line under it)
 * or took out (`del`, a line through it), itself or with its cell. These are not of its look: they go when the change is settled.
 */
export function linesDrawn(s: InlineStyle, cell?: Pick<CellPos, 'change'>): string {
  if (!cell?.change && !s.wrap?.some((w) => w.tag === 'ins' || w.tag === 'del')) return s.textDecoration;
  const own = linesOf(s.textDecoration), more = ([['underline', 'ins'], ['line-through', 'del']] as const).filter(([l, tag]) => (cell?.change === tag || s.wrap?.some((w) => w.tag === tag)) && !own.some((x) => x.line === l));
  return writeLines([...own, ...more.map(([line]) => ({ line }))]);
}

/** The style, standing in these elements. */
export function withWrap(s: InlineStyle, wrap: readonly Wrap[] | undefined): InlineStyle {
  if (wrap?.length) Object.defineProperty(s, 'wrap', { value: wrap, configurable: true });
  return s;
}

/** `text-autospace`: a little room between a Chinese or Japanese letter and a letter (`alpha`) or a digit (`digits`) of another script; `hanging-punctuation: allow-end`; and a break in any word (`word-break: break-all`), or beside any character (`line-break: anywhere`). */
/**
 * Marks that stand past the edge of a line (`hanging-punctuation`): an opening one at the start of
 * the first line, a closing one at the end of the last, a stop at the end of each. `part`: how much
 * of each, or by what it is (`--pagehtml-hanging-part: auto`).
 */
export interface Hanging { first?: true; last?: true; end?: true; part: number | 'auto' }
export interface Eastern { alpha?: true; digits?: true; hang?: true; anyLetter?: true; anywhere?: true }

/** What makes two styles look the same. */
export const styleKey = (s: Omit<InlineStyle, 'key'>) => `${s.fontFamily.join(',')}|${s.fontSize.toFixed(4)}|${s.fontWeight}|${s.fontStyle}|${s.fontKerning}|${+(s.letterSpacing ?? 0).toFixed(4)}|${s.lang}|${s.verticalAlign}|${s.lineHeight.toFixed(4)}|${s.textDecoration}|${s.color}|${s.backgroundColor}${letterKey(s)}`;

/** A stretch of a block's text in one style. Runs cover the text without gaps, in order. */
export interface Run {
  start: number;
  end: number;
  style: InlineStyle;
  /** A footnote call (`a role="doc-noteref"`): the `id` of the note it calls. */
  note?: string;
  /**
   * A page reference (`content: target-counter(attr(href url), page)`): the `id` it points
   * to and the counter style. Its text is the page number, computed after layout. `what` is
   * another field (fields.ts): the text of the block it points to, the page it is on itself, or
   * the number of pages, and these two point nowhere.
   */
  ref?: { target: string; style: CounterStyle; what?: 'text' | 'here' | 'all'; /** Before a page's number: the chapter's. */ prefix?: Prefix } | /** A named string, in a running element: its name and which. */ { target: string; style: CounterStyle; what: 'string'; which: 'first' | 'start' | 'last' | 'first-except' } | /** A counter (`counter(Figure)`), counted in the text's order: one more than the last of its name (`set`: this number; `same`: the last one again). */ { target: string; style: CounterStyle; what: 'count'; set?: number; same?: true };
  /** An image in the line (`img`): a run of one character, U+FFFC, as CSS Text treats an atomic inline. */
  image?: InlineImage;
}

/** A length that may lean on a width: px, and a share of it (`calc(50% - 20px)`). */
export type Share = number | { pct: number; px: number };
/** A length or a share at the left and at the right. */
export interface Sides2 { left: Share; right: Share }
export const shareOf = (s: Share, width: number) => (typeof s === 'number' ? s : (s.pct / 100) * width + s.px);

/** Borders by side; only sides that have one. */
export interface Sides { top?: CellBorder; right?: CellBorder; bottom?: CellBorder; left?: CellBorder }

export interface Tone { grey: number; light: number }

/**
 * An image as the file gives it. Its size on the page depends on the width of its line and
 * the height of the page, so the layout computes it.
 */
export interface InlineImage {
  /** The `data:` URL. */
  src: string;
  mime: string;
  /** The image's own size in pixels, its EXIF orientation applied (0 when it cannot be read). */
  naturalWidth: number;
  naturalHeight: number;
  /** CSS `width` and `height`: px, a percentage of the line's width, or null for `auto`. */
  width: number | { pct: number; px?: number } | null;
  height: number | null;
  /** CSS `max-width` (the format's default: 100%) and `max-height`, null for `none`. */
  maxWidth: number | { pct: number } | null;
  maxHeight: number | null;
  /** CSS `aspect-ratio`: the shape it is drawn in, when not its own. */
  aspectRatio?: number;
  /** Shrunk to the page when taller. */
  fitPage: boolean;
  /** Its margins; those at the sides may lean on the line's width. */
  margin?: { top: number; right: Share; bottom: number; left: Share };
  border?: Sides;
  /** `object-view-box`: what is cut off at each side, a share of the image's own size: top, right, bottom, left. */
  view?: readonly [number, number, number, number];
  /** `rotate`, degrees clockwise, and `scale: -1 1` and the like: how it is drawn. Its place does not change. */
  rotate?: number;
  mirror?: { x: boolean; y: boolean };
  /** How much of it is seen (`opacity`, 0 to 1), and its colors (`filter`): `grey` 0 to 1, `light` 1 as it is. */
  fade?: number;
  tone?: Tone;
  /** Out of the line, at this side of the paragraph, with the lines beside it. */
  float?: 'left' | 'right';
  /** How far under the top of a float the lines beside it begin to give it room (`shape-outside: inset(<top> 0 0 0)`), px. */
  shapeTop?: number;
  /** And how far from the left and the right edges of its margin box they come up to (`inset(<top> <right> 0 <left>)`). */
  shapeSides?: Sides2;
  /** Text at both its sides, a line of it on this side and then on the other (`--pagehtml-wrap: both`). */
  both?: true;
  /** The outline the lines beside a float come up to (`shape-outside: polygon(…) content-box`): corners, from the left and the top of the picture itself. */
  shape?: readonly (readonly [Share, Share])[];
  /** On the page and not in the text. */
  place?: Place;
  /** An equation and not a picture: its size and its drawing are the layout's, from the letters around it. */
  math?: MathEl;
  /** Its element's attributes, once an edit made it or changed it. */
  attrs?: Wrap['attrs'];
}

/**
 * Where a picture or a box stands that is put on the page, out of the text: its left and top edges, px from the left and the top of what they are measured from,
 * or which part of that it stands at. `z`: negative is behind the text.
 */
export interface Place {
  x: { from: 'column' | 'margin' | 'page'; at: number | 'left' | 'center' | 'right' };
  y: { from: 'paragraph' | 'margin' | 'page'; at: number | 'top' | 'center' | 'bottom' };
  z: number;
}

/** Two runs carry the same call or reference (or neither). */
const sameMark = (a: Run, b: Run) => a.note === b.note && a.ref?.target === b.ref?.target && a.ref?.style === b.ref?.style && a.ref?.what === b.ref?.what && !a.image && !b.image;

/** Two neighbouring runs look the same and are the same thing: laid out and drawn as one stretch, whatever elements they stand in. */
export const sameLook = (a: Run, b: Run) => a.end === b.start && a.style.key === b.style.key && (a.style === b.style || linesDrawn(a.style) === linesDrawn(b.style)) && !a.ref && !b.ref && sameMark(a, b);

/**
 * A paragraph's box: what stands between its margins and its
 * text. The left and right parts are already in the block's insets. The space above its
 * first line and below its last is border and padding together.
 */
export interface BlockBox {
  top: number; right: number; bottom: number; left: number;
  /** Used width in px and color; only sides that have one. */
  border?: { top?: CellBorder; right?: CellBorder; bottom?: CellBorder; left?: CellBorder };
  background?: string;
}

/** A tab stop: px from the start edge of the column or the cell. */
export interface TabStop { at: number; align: 'start' | 'center' | 'end' | 'decimal'; leader?: 'dotted' | 'dashed' | 'solid' }

/** A piece of a marker (`content` of `::marker`): text, or a counter. `list-item` is the item's own number. */
export type MarkerPart = { text: string } | { counter: string; style: CounterStyle };

/** What a block does to the document's counters, in the order CSS has it, and the marker it draws of them. */
export interface BlockCounters {
  ops: readonly { name: string; n: number; set?: true }[];
  /** The marker's `content`. Missing: it only counts. */
  parts?: readonly MarkerPart[];
  /** The value of `list-item` here. */
  item?: number;
}

/** The list an item an edit made is in: items that follow one another in lists of one kind are one list. */
export interface ListMark {
  tag: 'ol' | 'ul';
  /** `list-style-type`. */
  type: string;
  dir: 'rtl' | 'ltr';
  /** Attributes of the `li` around the paragraph. */
  li?: Wrap['attrs'];
}

/** A block's computed paragraph style, in px, with physical insets from the column's edges. */
export interface BlockFormat {
  /** The paragraph is hidden, and shown to whoever edits (ReadOptions.hidden). */
  hidden?: true;
  /** The block's own text style: the strut of every line, and the style of a space. */
  base: InlineStyle;
  lineHeight: number;
  indent: number;
  /** Collapsed margin above the block (CSS margin collapsing, ancestors included). */
  marginBefore: number;
  /**
   * The part of marginBefore that is the block's own and its opening ancestors' (their
   * margin-top), without the margins of what closed before it. After a forced page break
   * this is what stays at the top of the page (CSS Fragmentation §5.2). Missing: marginBefore.
   */
  marginBeforeOwn?: number;
  marginAfter: number;
  insetLeft: number;
  insetRight: number;
  align: 'justify' | 'start' | 'end' | 'center';
  /** A forced break before the block, and the side of the page it starts on, if any. */
  breakBefore?: 'page' | 'left' | 'right';
  /** A forced column break before the block (`break-before: column`): in columns only. */
  columnBreak?: true;
  /** `string-set` of the elements that start with this block (running heads). */
  stringSet?: StringSet[];
  /** The page name (`page`) of the block's elements: its pages take the `@page name` rules. */
  pageName?: string;
  /** `counter-set: page N`: the page its first line is on has this number, and the pages after it go on from there. */
  pageNumber?: number;
  /** Of a footnote (`footnote-display`): it goes on in the line of the note before it, when it is of one line, or whatever its length. */
  noteRun?: 'compact' | 'inline';
  /** Of a footnote (`--pagehtml-note-area`): the area of the page it stands in. Missing, or one the page has not: `footnote`. */
  noteArea?: string;
  keepWithNext?: boolean;
  /** Inside an element with `break-inside: avoid`: the same number for every block in it (the outermost such element). */
  breakInsideAvoid?: number;
  orphans: number;
  widows: number;
  lineBreaking: 'optimal' | 'greedy';
  /** `hyphens`: words of a language with patterns part at the end of a line, or none does. Missing: only where the text has a soft hyphen. */
  hyphens?: 'auto' | 'none';
  /** The block's own borders, padding and background, when it has any. */
  box?: BlockBox;
  /** List marker ("3.", "•"), drawn outside the text at the inline start. */
  marker?: string;
  /** What stands between the marker and the text: a space when missing. A tab goes to its stop. */
  markerTail?: string;
  /** `list-style-position: inside`: the marker opens the first line, and the text stands after it. */
  markerInside?: true;
  /** The marker's own style, when `::marker` gives it one. */
  markerStyle?: InlineStyle;
  counters?: BlockCounters;
  /** The paragraph's tab stops, when it has any, and the distance of those after them. */
  /** No line is lower than this, px (`--pagehtml-line-height-min`). */
  lineMin?: number;
  /** At the foot of a page with no notes a line stands when this much of it does, px (`--pagehtml-line-height-fit`). */
  lineFit?: number;
  /** Every line is as high as a whole number of these, px (`line-height-step`). */
  lineStep?: number;
  /** The baselines stand on a grid (`line-snap: baseline`): how far its lines are from each other, px, and the text they are the baselines of. */
  grid?: { step: number; base: InlineStyle };
  /** A justified line is filled between its letters too (`text-justify: inter-character`), and the last one as the others (`text-align-last: justify`). */
  letterFill?: true;
  fillLast?: true;
  /** The last line stands in the middle, and one before a forced break too (`text-align-last: center`), however the others stand. */
  centerLast?: true;
  /** How much of what a justified line lacks goes into its Arabic words (`--pagehtml-kashida`). */
  kashida?: 'low' | 'medium' | 'high';
  /** Hebrew letters of a justified line whose spaces are too wide are drawn by the wide ones of their font (`--pagehtml-wide-letters`). */
  wideLetters?: true;
  /** Past what width of a space, px, a justified line is filled between its letters too, and by how much after each at most (`--pagehtml-word-space-max`, `--pagehtml-letter-space-max`). */
  spaceMax?: { word: number; letter: number };
  /** The part of its width a space of a justified line may shrink to (`--pagehtml-word-space-min`); without it, 2/3 where the whole paragraph is broken at once, and all of it line by line. */
  spaceMin?: number;
  /** The least its last line should be long, px (`--pagehtml-last-line-min`). */
  lastMin?: number;
  /** Its lines from the second to this one start after its first word, `gap` px from it, or a space (`--pagehtml-opening-word`). */
  opening?: { lines: number; gap?: number };
  hanging?: Hanging;
  /** What it says of Chinese and Japanese text, and of where words may break. */
  eastern?: Eastern;
  /** A word wider than its line is broken where the line ends (`overflow-wrap: break-word`). */
  breakWords?: true;
  /** Its lines are not counted where the page numbers them (`--pagehtml-line-count: none`). */
  uncounted?: true;
  /** Its insets change places on the other side of the leaf (`--pagehtml-mirror-margins: auto`). */
  mirror?: true;
  /** Of parted words: how many lines one after another may end in one, how much of a line may stay empty before a word is parted, px, and that one in capitals is not. */
  hyphenLimit?: { lines?: number; zone?: number; caps?: false };
  tabStops?: readonly TabStop[];
  tabSize?: number;
}

/**
 * Where a block came from in the file it was read from, so that writing keeps
 * what the model does not hold: the elements, their attributes and classes, comments, and
 * elements outside the format. `element`: all the inline content of `node`. `range`: its
 * children from..to-1 (an anonymous block, CSS 2.1 §9.2.1.1). `float`: a `float: footnote`
 * element, whose note this block is. Blocks made by splitting one share its source.
 */
export interface BlockSource {
  tree: SourceTree;
  node: unknown;
  kind: 'element' | 'range' | 'float';
  from?: number;
  to?: number;
  /** The text the block had when it was read: a block that still has it, unchanged, is written as it was. */
  text?: string;
  /** The version the block had when it was read; none: 0. */
  version?: number;
  /** Ids held by elements inside the block's content: written anew with it, they go with its runs. */
  ids?: string[];
  /** The direction the block had when it was read. */
  dir?: 'ltr' | 'rtl';
  /** A block made from another (a split, Enter, a paste): it takes the element's tag, not its place. */
  copy?: boolean;
}

/** The parsed file, and what the reader put aside from blocks' inline content. */
export interface SourceTree {
  /** The document node (parse5's tree). */
  root: unknown;
  /** Inline nodes the model does not hold (an image, a hidden element), by the number in their anchor `\u0000k<n>`. */
  keeps: unknown[];
  /** Every source that made a block, in order: one no block claims any more was removed. */
  sources: BlockSource[];
  /** The edition of the format the file is of. */
  edition?: number;
  /** What the reader found that is not in the format, apart from the stylesheet's own report (check.ts). */
  found?: Map<string, number>;
  /** For each of these, the nodes it was found at, where the reader was at one. */
  foundAt?: Map<string, unknown[]>;
  /** The `style` elements that are the file's own, in order: their text is what an edit of the stylesheet changes. */
  sheets?: unknown[];
  /** How the file's stylesheet sees its elements: the writer asks it what text looks like where it is put. */
  look?: import('./dress').Look;
  /** The page setup the file was read with: the writer chooses fonts for its margin boxes too. */
  page?: import('./page').PageSetup;
  /** The fonts the file embeds outside the writer's sheet of them (FONTS_NOTE): its own, which a save keeps. */
  ownFonts?: import('./fonts').EmbeddedFont[];
  /** The class the file gives its tabs: one an edit makes is written so. */
  tabClass?: string;
  /** The file asks whoever writes in it to have the changes recorded; `trackRead`: as it was read. */
  track?: boolean;
  trackRead?: boolean;
  /** The template the document is of (`pagehtml-template`), which says what tools an editor shows; `templateRead`: as it was read. */
  template?: string;
  templateRead?: string;
  /** Comments of reviewers, by id (review.ts). `commentsRead`: as the file has them, to tell whether they changed. */
  comments?: Map<string, import('./review').Comment>;
  commentsRead?: string;
  /** Ids an edit gave to places of the text (fields.ts), which no element of the file has. */
  made?: Set<string>;
  /** Those no text pointed at when the file was read. */
  loose?: Set<string>;
  /** Where the document's counters start (`counter-reset` on `body`). */
  counters?: ReadonlyMap<string, number>;
}

/** An anchor that stands for an inline node the model does not hold (SourceTree.keeps). */
export const KEEP = '\u0000k';
/** An anchor that is the place of a comment on no text (review.ts): before the comment's id. */
export const POINT = '\u0000c';
/** An anchor that is no `id` of the file. */
export const isMark = (a: { id: string }): boolean => a.id[0] === '\u0000';

export interface Block {
  id: number;
  type: BlockType;
  /** Whitespace already collapsed as CSS does; a forced line break (<br>) is "\n". */
  text: string;
  dir: 'rtl' | 'ltr';
  /** Bumped on every change of text, so caches keyed by (id, version) stay right. */
  version: number;
  /** Styled runs (documents read from the profile's HTML). Without them the whole text has the block's style. */
  runs?: Run[];
  format?: BlockFormat;
  /**
   * A block of a footnote (`aside role="doc-footnote"`): the note's `id`. It is not in the
   * flow: it goes to the foot of the page of the note's first call.
   */
  note?: string;
  /**
   * A block of an endnote (`li` in the `ol` of a `section role="doc-endnotes"`): the note's `id`. It is in the flow,
   * where the file has it; its text is its own all the same, and goes with its last call.
   */
  endnote?: string;
  /** Targets of links and page references (`id`) in the block: where each starts. Also the places of kept inline nodes (KEEP). */
  anchors?: { id: string; offset: number }[];
  /** Where it came from in the file. Missing: a block made in the editor, written anew. */
  source?: BlockSource;
  /** The element the block has now, when an edit gave it another tag, class or style than its source's. Without an id. */
  element?: Wrap;
  /** An item of a list an edit made, or (null) a paragraph an edit took out of the lists around it in the file (lists.ts). Missing: as the file has it. */
  list?: ListMark | null;
  /** Its lasting id in the file (`data-pagehtml-block`, blockid.ts). */
  blockId?: string;
  /** Its end was put in, or taken out, by itself (blockid.ts). */
  end?: BlockEnd;
  /** The table cell the block is in. The blocks of a cell follow one another. */
  cell?: CellPos;
  /** The element with columns the block is in. The blocks of one follow one another. */
  multicol?: MultiCol;
  /** The `caption` of the table that stands right after the block, or right before it. The blocks of one follow one another. */
  caption?: Caption;
}

/** What a table's `caption` says of its blocks: over the table, or under it (`caption-side`). */
export interface Caption { side: 'top' | 'bottom' }

/**
 * An element with columns (`columns`): its blocks are laid out in
 * `count` columns with `gap` between them, in the order of `dir`. Its insets are those of its
 * content box from the page's column; its blocks' insets already hold them. It is a block
 * formatting context: margins do not collapse through it.
 */
export interface MultiCol {
  id: number;
  count: number;
  gap: number;
  /** Columns of different widths (`--pagehtml-column-widths`): each one's width and the gap after it, in turns, as shares of the element's width. */
  widths?: number[];
  /** The line between columns (`column-rule`). */
  rule?: CellBorder;
  /** A column that ends before the longest of its page is stretched to it (`align-content: space-between`): how much each space may grow, px; Infinity for no limit. */
  stretch?: number;
  dir: 'rtl' | 'ltr';
  insetLeft: number;
  insetRight: number;
  /** Its margins (marginBefore collapsed with the margins before it, as a block's), and a forced break before it. */
  marginBefore: number;
  marginAfter: number;
  breakBefore?: 'page' | 'left' | 'right';
}

/**
 * A table, shared by all its cells. Its grid comes from the rows in
 * order, each cell taking the first free column (HTML, "forming a table").
 */
export interface TablePos {
  /** One number per table in the document, in reading order. */
  id: number;
  /** The table's own direction: the columns run from its start side. */
  dir: 'rtl' | 'ltr';
  /** The direction of the box the table is in: the table stands at that box's start edge. */
  placeDir: 'rtl' | 'ltr';
  /** `border-spacing`: between the columns, and between the rows (px). */
  spacing: [number, number];
  /** `border-collapse: collapse`: each line is in the cell that draws it already, and only the writing of an edit asks. */
  collapsed?: true;
  /** The table's margins and those of its ancestors at the sides (px), as a block's. */
  insetLeft: number;
  insetRight: number;
  /** A row, a cell or the look of it waits for an answer. */
  reviewed?: true;
  rows: number;
  cols: number;
  /** The rows of `thead`, first in the grid: they stand again at the top of each page the table continues on. */
  headRows: number;
  /** Every cell, in reading order, empty ones too. */
  cells: CellPos[];
  /** The cell the table is in, for a table inside a table. */
  parent?: CellPos;
  /** The margins before the table, collapsed (as a block's marginBefore), and after it. */
  marginBefore: number;
  marginAfter: number;
  /** Of one that floats: the space of what is before it, under which it stands. Its own margins collapse with none. */
  above?: number;
  /** `table-layout: fixed` with a width: the columns by `col`, not by their content. */
  fixed?: FixedTable;
  /** A margin of `auto` at a side: the table is centered, or stands at the other side. */
  autoLeft?: true;
  autoRight?: true;
  /** `--pagehtml-table-fit: shrink`: wider than the text, it is made narrower: less room in its cells, and then smaller letters, down to this share of their size. */
  fit?: number;
  /** `height` of each `tr` (px, 0 when none): the least height of the row. */
  rowMin?: number[];
  /** The rows a page may cut (`break-inside: auto` on `tr`): the others stand whole, but for one higher than a page. */
  rowCut?: boolean[];
  /** `break-inside: avoid` on the table, or around it: its blocks then have one `breakInsideAvoid`, that of the outermost such element. */
  whole?: true;
  /** A forced break before the table (as a block's). */
  breakBefore?: 'page' | 'left' | 'right';
  /** It stands on its side, on pages of its own (`writing-mode`): 90, its lines go down and its first row is at the right; 270, they go up. Its lengths are as those of a table that stands straight. */
  turn?: 90 | 270;
  /** It stands at this side with the text beside it; its side margins, which its insets then do not hold, and where the text beside it begins to give it room. */
  float?: 'left' | 'right';
  floatMargin?: { left: Share; right: Share };
  shapeTop?: number;
  shapeSides?: Sides2;
  /** Text at both its sides (`--pagehtml-wrap: both`), as beside a picture. */
  both?: true;
  /** The tops of its first letters stand with those of the first line beside it (`--pagehtml-opening-align: top`). */
  openTop?: true;
  /** On the page and not in the text: a box only, and how it is turned, degrees. */
  place?: Place;
  rotate?: number;
  /** Its height is `rowMin` whatever is in it, and what goes past it is not seen (`height` with `overflow: hidden`). */
  clip?: true;
  /** Boxes on the page with one name are one run of text (`--pagehtml-flow`): what does not fit in one goes on in the next, in the order of the document. */
  flow?: string;
  /** It is no table of the file, but a box of paragraphs (`div` with `float` or `position: absolute`): one cell. */
  frame?: true;
  /** An edit made it, or changed its rows and columns. */
  made?: MadeTable;
}

/**
 * The elements of a table an edit made or changed: the writer writes the table from
 * them. What a cell held in the file stays where it was read, inside the cell's node.
 */
export interface MadeTable {
  wrap: Wrap;
  /** What stands before the rows and is no column, but for the caption, whose blocks are of the document. As HTML. */
  lead: string;
  /** One for each column of the grid. */
  cols: Wrap[];
  /** Rows of the same `group` object, one after another, stand in one element. */
  rows: { wrap: Wrap; group: Wrap }[];
  /** The table it was in the file. */
  node?: unknown;
}

/** The elements a table and a cell were read from, for an edit that takes the table apart. */
export const tableSource = new WeakMap<TablePos, { el: unknown; cols: { attrs: Wrap['attrs'] }[]; lead: unknown[]; rows: { el: unknown; group: unknown }[] }>();
export const cellSource = new WeakMap<CellPos, unknown>();

/** The width of a fixed table: a length, a share of its place, or the smaller of both; and of each column. */
export interface FixedTable {
  width: number | { pct: number; px?: number };
  /** The table's own side margins, which its percentage does not leave out (px). */
  margins: number;
  /** What the padding and the lines of a box add to a share of the line, px (a length has them in it). */
  added?: number;
  /** A length (px), a share of the table's width less its spacing, or null for a column without a width. */
  cols: (number | { pct: number } | null)[];
}

/** A border of a cell: its used width (px) and its color. */
export interface CellBorder { width: number; color: string; /** Missing: solid. */ style?: 'double' | 'dotted' | 'dashed'; /** Of a page only: drawings, or a line of two widths. */ art?: BorderArt }

/** A cell of a table. Its blocks' insets already hold its left and right padding and border. */
export interface CellPos {
  table: TablePos;
  row: number;
  col: number;
  rowSpan: number;
  colSpan: number;
  /** Padding and border above and below the content (px): the distance from the cell's edge to its content. */
  paddingTop: number;
  paddingBottom: number;
  /** Padding and border at the sides (px): an empty cell has no block to carry them. */
  paddingLeft: number;
  paddingRight: number;
  /** The cell's borders: used width in px (already in the padding above) and color; only sides that have one. */
  border?: { top?: CellBorder; right?: CellBorder; bottom?: CellBorder; left?: CellBorder };
  /** `background-color` of the cell, when it has one: under its border box. */
  background?: string;
  /** It was put in or taken out, itself or with its row (or a cell of another table around it), and waits for an answer. */
  change?: 'ins' | 'del';
  /** `vertical-align` of the cell: where its content stands in its row. */
  align: 'top' | 'middle' | 'bottom' | 'baseline';
  /** Its lines stand on their side (`writing-mode`), turned by so many degrees: 90, from top to bottom; 270, from bottom to top. */
  turn?: 90 | 270;
  /** Its element, in a table with `made`: without its spans. `node`: the one it was in the file, with what it holds. */
  made?: { wrap: Wrap; node?: unknown };
}

/**
 * A place in the text. `side` says which neighbour the place belongs to: `before` (the
 * default) is the character at the offset, `after` the character before it. The two are
 * the same place on screen except where the direction changes (the offset between a
 * Hebrew word and an English one has two places) and at a line break (the end of one
 * line, or the start of the next).
 */
export interface Position {
  block: number;
  offset: number;
  side?: 'before' | 'after';
}

export class Doc {
  readonly blocks: Block[] = [];
  private index = new Map<number, number>();
  private nextId = 1;
  private styles: Map<string, InlineStyle> | null = null;

  constructor(blocks: Omit<Block, 'id' | 'version'>[] = []) {
    for (const b of blocks) this.blocks.push({ ...b, id: this.nextId++, version: 0 });
    this.reindex();
  }

  private reindex() {
    this.index.clear();
    this.blocks.forEach((b, i) => this.index.set(b.id, i));
  }

  indexOf(id: number): number {
    const i = this.index.get(id);
    if (i === undefined) throw new Error(`no block ${id}`);
    return i;
  }

  get(id: number): Block {
    return this.blocks[this.indexOf(id)];
  }

  /** An id no block has or will have: an editor names a block before it is in the document. */
  newId(): number {
    return this.nextId++;
  }

  /** The one object of a style in this document: runs of one style compare by it. */
  style(s: InlineStyle): InlineStyle {
    if (!this.styles) {
      this.styles = new Map();
      for (const b of this.blocks) for (const x of [b.format?.base, ...(b.runs ?? []).map((r) => r.style)]) if (x && !this.styles.has(styleId(x))) this.styles.set(styleId(x), x);
    }
    const id = styleId(s);
    return this.styles.get(id) ?? (this.styles.set(id, s), s);
  }

  /** A style with something changed, in the same elements. */
  restyle(s: InlineStyle, change: Partial<Omit<InlineStyle, 'key' | 'wrap'>>): InlineStyle {
    const made = { ...s, ...change };
    if (!made.letterSpacing) delete made.letterSpacing;
    const said = letterLook(made);
    for (const k of LETTER_PROPS) if (said[k] === undefined) delete made[k];
    made.key = styleKey(made);
    return this.style(withWrap(made, s.wrap));
  }

  /** The block is in the document. */
  has(id: number): boolean {
    return this.index.has(id);
  }

  /**
   * Replace a block's text. With runs, the edit is the change between old and new text:
   * the common start and end keep their runs, and inserted text takes the style of the
   * run it is typed into, as in a word processor.
   */
  setText(id: number, text: string): Block {
    const b = this.get(id);
    if (b.runs?.length) b.runs = adjustRuns(b.runs, b.text, text);
    if (b.anchors) b.anchors = adjustAnchors(b.anchors, b.text, text);
    b.text = text;
    b.version++;
    return b;
  }

  /**
   * The text of a page reference: run `k` of the block takes `text`, in its own style and
   * still a reference; what follows moves with it. The layout writes the page number this way.
   */
  setRefText(id: number, k: number, text: string): Block {
    const b = this.get(id);
    const run = b.runs![k];
    const delta = text.length - (run.end - run.start);
    b.text = b.text.slice(0, run.start) + text + b.text.slice(run.end);
    for (let j = k + 1; j < b.runs!.length; j++) { b.runs![j].start += delta; b.runs![j].end += delta; }
    if (b.anchors) for (const a of b.anchors) if (a.offset >= run.end && a.offset > run.start) a.offset += delta;
    run.end += delta;
    b.version++;
    return b;
  }

  /**
   * Split a block at an offset (Enter): the first part keeps the id, the second is a new
   * block. Its type and format follow newBlockAfter when the offset is the end of a heading,
   * and the block's own otherwise. `rest` and `runs`, from the inverse of a join, put back
   * the exact block that was joined in (id included) and the exact runs of the first part.
   * `newId`: the id of the new block, from newId().
   */
  split(id: number, offset: number, rest?: Block, runs?: Run[], newId?: number): Block {
    const i = this.indexOf(id);
    const b = this.blocks[i];
    let r: Block;
    if (rest) {
      r = { ...rest, runs: rest.runs?.map((x) => ({ ...x })) };
      this.nextId = Math.max(this.nextId, r.id + 1);
    } else {
      const like = offset === b.text.length && /^h[1-6]$/.test(b.type) ? newBlockAfter(this, id) : { ...sameKind(b), text: '' };
      if (newId !== undefined && this.index.has(newId)) throw new Error(`block ${newId} is already in the document`);
      r = { ...like, id: newId ?? this.newId(), version: 0, text: b.text.slice(offset) };
      this.nextId = Math.max(this.nextId, r.id + 1);
      if (b.runs) {
        r.runs = b.runs.filter((x) => x.end > offset).map((x) => ({ ...x, start: Math.max(0, x.start - offset), end: x.end - offset }));
        if (!r.runs.length) r.runs = like.runs?.length ? [{ start: 0, end: 0, style: like.runs[0].style }] : [{ start: 0, end: 0, style: b.runs[b.runs.length - 1].style }];
      }
    }
    if (!rest && b.anchors) {
      const after = b.anchors.filter((a) => a.offset > offset || (a.offset === offset && offset > 0));
      if (after.length) r.anchors = after.map((a) => ({ id: a.id, offset: a.offset - offset }));
      else delete r.anchors;
      b.anchors = b.anchors.filter((a) => !after.includes(a));
      if (!b.anchors.length) delete b.anchors;
    } else if (rest && b.anchors) {
      // One right at the split went with the second part, which has it.
      b.anchors = b.anchors.filter((a) => a.offset <= offset && !rest.anchors?.some((x) => x.id === a.id));
      if (!b.anchors.length) delete b.anchors;
    }
    if (runs) b.runs = runs.map((x) => ({ ...x }));
    else if (b.runs) {
      b.runs = b.runs.filter((x) => x.start < offset || x.start === 0).map((x) => ({ ...x, end: Math.min(x.end, offset) }));
      b.runs = normalRuns(b.runs);
    }
    b.text = b.text.slice(0, offset);
    b.version++;
    this.blocks.splice(i + 1, 0, r);
    this.reindex();
    return r;
  }

  /** Join a block with the one after it (Backspace at the start of the next, Delete at the end of this). Returns the block that left. */
  join(id: number): Block {
    const i = this.indexOf(id);
    const a = this.blocks[i], b = this.blocks[i + 1];
    if (!b) throw new Error(`block ${id} is the last`);
    const gone: Block = { ...b, runs: b.runs?.map((x) => ({ ...x })), anchors: b.anchors?.map((x) => ({ ...x })) };
    if (!gone.anchors) delete gone.anchors;
    const shift = a.text.length;
    if (a.runs || b.runs) {
      const ar = a.runs ?? [], br = (b.runs ?? []).map((x) => ({ ...x, start: x.start + shift, end: x.end + shift }));
      a.runs = normalRuns([...ar, ...br]);
    }
    if (b.anchors) a.anchors = [...(a.anchors ?? []), ...b.anchors.map((x) => ({ id: x.id, offset: x.offset + shift }))];
    a.text += b.text;
    a.version++;
    this.blocks.splice(i + 1, 1);
    this.reindex();
    return gone;
  }

  /** Put a block after another (null: first). With an id (the inverse of a removal), that id. */
  insert(after: number | null, block: Omit<Block, 'id' | 'version'> & { id?: number; version?: number }): Block {
    const at = after === null ? 0 : this.indexOf(after) + 1;
    const id = block.id ?? this.nextId++;
    if (this.index.has(id)) throw new Error(`block ${id} is already in the document`);
    this.nextId = Math.max(this.nextId, id + 1);
    const b: Block = { ...block, id, version: block.version ?? 0, runs: block.runs?.map((x) => ({ ...x })) };
    // The runs cover the text: a block made empty (newBlockAfter) and given text keeps the style of its run.
    const last = b.runs?.[b.runs.length - 1];
    if (last && last.end < b.text.length) last.end = b.text.length;
    this.blocks.splice(at, 0, b);
    this.reindex();
    return b;
  }

  /** Take a block out. A document always keeps one block. */
  remove(id: number): Block {
    if (this.blocks.length === 1) throw new Error('the last block cannot be removed');
    const i = this.indexOf(id);
    const [b] = this.blocks.splice(i, 1);
    this.reindex();
    return b;
  }
}

/** The source of a block made from another: the same element and file, not its place. */
export function copyOf(s: BlockSource): BlockSource {
  const c = { kind: s.kind, copy: true } as BlockSource;
  Object.defineProperties(c, { tree: { value: s.tree }, node: { value: s.node }, dir: { value: s.dir } });
  return c;
}

/** An item's list without the number that is its own. */
const plainItem = (l: ListMark): ListMark => (l.li?.some((a) => a.name === 'value') ? { ...l, li: l.li.filter((a) => a.name !== 'value') } : l);

/** The block's kind without what belongs to its place alone: no list marker, no page break before. */
/** The note a block is of, at the foot of a page or at the end. */
export const noteOf = (b: Pick<Block, 'note' | 'endnote'>): string | undefined => b.note ?? b.endnote;

export function sameKind(b: Block): Omit<Block, 'id' | 'version'> {
  return { type: b.type, text: b.text, dir: b.dir, note: b.note, ...(b.endnote !== undefined ? { endnote: b.endnote } : {}), cell: b.cell, multicol: b.multicol, ...(b.caption ? { caption: b.caption } : {}), source: b.source && copyOf(b.source), ...(b.element ? { element: b.element.tag === 'li' ? { ...b.element, attrs: b.element.attrs.filter((a) => a.name !== 'value') } : b.element } : {}), ...(b.list !== undefined ? { list: b.list && plainItem(b.list) } : {}), format: b.format && { ...b.format, marker: undefined, breakBefore: undefined, columnBreak: undefined, stringSet: undefined, pageNumber: undefined }, runs: b.runs?.length ? [{ start: 0, end: 0, style: b.runs[b.runs.length - 1].style }] : undefined };
}

/**
 * The empty block that Enter at the end of a block makes, or that a paste adds after it.
 * After a heading it is a paragraph, like the paragraph nearest to it in the same text (the
 * next one, else the one before), as Word's "next style: Normal" does; with no paragraph in
 * the document, it keeps the heading's look. After anything else it is a block of the same
 * kind, in the style of the end of the block. Never with a list marker or a page break.
 */
export function newBlockAfter(doc: Doc, id: number): Omit<Block, 'id' | 'version'> {
  const i = doc.indexOf(id);
  const b = doc.blocks[i];
  if (/^h[1-6]$/.test(b.type)) {
    // A paragraph of the same text: in a note, of the note; in a cell, of the cell; in the flow, not a footnote's, nor a table's,
    // which may be white on a dark ground that the new one has not. For a cell with none, one of the flow.
    const nearest = (cell: Block['cell']): Block | undefined => {
      const near = (x: Block) => x.type === 'p' && x.note === b.note && x.endnote === b.endnote && x.cell === cell && (!x.caption || x.caption === b.caption);
      for (let k = i + 1; k < doc.blocks.length; k++) if (near(doc.blocks[k])) return doc.blocks[k];
      for (let k = i - 1; k >= 0; k--) if (near(doc.blocks[k])) return doc.blocks[k];
      return undefined;
    };
    const like = nearest(b.cell) ?? (b.cell ? nearest(undefined) : undefined);
    if (like) {
      const k = sameKind(like);
      if (like.runs?.length) k.runs = [{ start: 0, end: 0, style: like.format?.base ?? like.runs[0].style }];
      return { ...k, text: '', dir: b.dir, note: b.note, endnote: b.endnote, multicol: b.multicol, cell: b.cell, caption: b.caption };
    }
    return { ...sameKind(b), type: 'p', text: '' };
  }
  return { ...sameKind(b), text: '' };
}

/** Runs without empty ones, equal neighbours merged; an empty text keeps one empty run for its style. */
export function normalRuns(runs: Run[]): Run[] {
  const out: Run[] = [];
  for (const r of runs) {
    if (r.end <= r.start) continue;
    const last = out[out.length - 1];
    if (last && last.style === r.style && sameMark(last, r) && last.end === r.start) last.end = r.end;
    else out.push({ ...r });
  }
  if (!out.length && runs.length) return [{ start: 0, end: 0, style: runs[0].style }];
  return out;
}

function adjustRuns(runs: Run[], before: string, after: string): Run[] {
  let pre = 0;
  while (pre < before.length && pre < after.length && before[pre] === after[pre]) pre++;
  let suf = 0;
  while (suf < before.length - pre && suf < after.length - pre && before[before.length - 1 - suf] === after[after.length - 1 - suf]) suf++;
  // One style per character of the old text, then of the new one.
  const old: InlineStyle[] = new Array(before.length);
  const oldMark: (Run | undefined)[] = new Array(before.length);
  for (const r of runs) for (let i = r.start; i < r.end; i++) { old[i] = r.style; oldMark[i] = r.note !== undefined || r.ref || r.image ? r : undefined; }
  const typed = old[pre - 1] ?? old[pre] ?? runs[0].style;
  const styles: InlineStyle[] = new Array(after.length);
  const insEnd = after.length - suf;
  // Typed text is never part of a footnote call, a page reference or an image.
  const marks: (Run | undefined)[] = new Array(after.length);
  for (let i = 0; i < after.length; i++) {
    const o = i < pre ? i : i < insEnd ? -1 : i - after.length + before.length;
    styles[i] = o < 0 ? typed : old[o];
    marks[i] = o < 0 ? undefined : oldMark[o];
  }
  const out: Run[] = [];
  for (let i = 0; i < after.length; i++) {
    const last = out[out.length - 1];
    const m = marks[i];
    if (last && last.style === styles[i] && last.note === m?.note && last.ref === m?.ref && !last.image && !m?.image) last.end = i + 1;
    else { const run: Run = { start: i, end: i + 1, style: styles[i] }; if (m?.note !== undefined) run.note = m.note; if (m?.ref) run.ref = m.ref; if (m?.image) run.image = m.image; out.push(run); }
  }
  return out.length ? out : [{ start: 0, end: 0, style: typed }];
}

/** Anchors through an edit: one in the replaced text goes to its start. */
export function adjustAnchors(anchors: { id: string; offset: number }[], before: string, after: string): { id: string; offset: number }[] {
  let pre = 0;
  while (pre < before.length && pre < after.length && before[pre] === after[pre]) pre++;
  let suf = 0;
  while (suf < before.length - pre && suf < after.length - pre && before[before.length - 1 - suf] === after[after.length - 1 - suf]) suf++;
  return anchors.map((a) => ({ id: a.id, offset: a.offset <= pre ? a.offset : a.offset >= before.length - suf ? a.offset - before.length + after.length : pre }));
}
