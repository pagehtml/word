// The cascade for the profile: which declarations apply to an element (origin, !important,
// specificity, order), inheritance, and computed values in px. Only the properties the
// profile lists are computed; anything else is counted in the report.
import { decorate, decorated, figuresOf, joinsOf, marksOf, setsOf, shadowOf, strokeOf, type Decorating, type EmphasisMark } from './letters';
import { AREA_NAME, COUNTER_STYLES, type CounterStyle } from './page';
import { parseColumnWidths, parseCounters, parseTabStops, type CounterOp } from './tabs';
import type { Place, Share, Sides2, TabStop, Tone } from './model';
import { familiesOf } from './cssstring';
import { answered, themeOf, type Theme } from './theme';
import { matches, parseDeclarations, parseStylesheet, type Declaration, type Selector, type SelectorElement, type Stylesheet } from './css';

export const PX_PER_PT = 96 / 72;
export const PX_PER_MM = 96 / 25.4;

export type Display = 'block' | 'inline' | 'list-item' | 'none';

/** How small the letters of a table that is made to fit may come to, when it does not say. */
const FIT = 0.6;
/** `--pagehtml-table-fit`: 0 for `none`, the least share of the letters' size for `shrink`, and null for what it is not. */
export function tableFit(v: string): number | null {
  if (v.trim() === 'none') return 0;
  const m = /^shrink(?:\s+(\d*\.?\d+))?$/.exec(v.trim()), n = m ? (m[1] === undefined ? FIT : +m[1]) : NaN;
  return n > 0 && n <= 1 ? n : null;
}

export interface Computed {
  /** It is hidden, or in what is, and shown all the same (Cascade.showing). */
  hidden?: true;
  display: Display;
  direction: 'rtl' | 'ltr';
  lang: string;
  fontFamily: string[];
  fontSize: number;
  fontWeight: number;
  fontStyle: 'normal' | 'italic';
  /** `none` turns the font's kerning off; `auto` and `normal` keep it. */
  fontKerning: 'auto' | 'none';
  /** `letter-spacing` in px; `normal` is 0. */
  letterSpacing: number;
  /** A number is a factor of the font size (inherited as a factor); `px` is a length. */
  /** `normal`: the file says none, and each browser has its own; 1.2 is taken, and a check says so. */
  lineHeight: { factor: number; normal?: true } | { px: number };
  textAlign: 'start' | 'end' | 'left' | 'right' | 'center' | 'justify';
  textIndent: number;
  marginTop: number; marginRight: number; marginBottom: number; marginLeft: number;
  paddingTop: number; paddingRight: number; paddingBottom: number; paddingLeft: number;
  breakBefore: string; breakAfter: string; breakInside: string;
  orphans: number; widows: number;
  verticalAlign: 'baseline' | 'super' | 'sub';
  textDecoration: string;
  /** What it says of its letters (letters.ts): `caps` and `stretch` are inherited, `rise` (px) and `outline` are seen on what is in it (dress.ts, carried). */
  caps?: 'upper' | 'small'; stretch: number; rise: number; outline?: string; /** The parts of `outline`, as they were said. */ outlineParts?: BorderSide; shadow?: string; stroke?: string;
  /** And of what it asks of the font, and its emphasis marks, all inherited. */
  joins?: string; figures?: string; sets?: string; marks?: EmphasisMark; marksUnder?: true;
  color: string;
  backgroundColor: string;
  listStyleType: CounterStyle | 'disc' | 'none';
  lineBreaking: 'optimal' | 'greedy';
  hyphens: 'manual' | 'auto' | 'none';
  float: string;
  /** `content` and `string-set` as written: read by the page's margin boxes and by running heads. */
  content: string;
  stringSet: string;
  /** `position: running(name)`: out of the text, for a margin box (`element(name)`). */
  running?: string;
  /** `position: absolute`, and where: `--pagehtml-place-x`, `--pagehtml-place-y`, `z-index`. */
  absolute: boolean; placeX: Place['x']; placeY: Place['y']; zIndex: number;
  /** The least height of a box, and where its text stands in it (`align-content`). */
  minHeight: number; /** `overflow: hidden`. */ clip: boolean; /** `--pagehtml-flow`. */ flow: string | null; alignContent: 'start' | 'center' | 'end' | 'space-between'; /** `--pagehtml-gap-stretch-max`, px: null is no limit, undefined half the letters' size. */ stretchMax?: number | null;
  /** `page`: a page name, or `auto` (not inherited; the walk carries the nearest one). */
  page: string;
  /** `vertical-align` as written, for a margin box (top, middle, bottom). */
  verticalAlignRaw: string;
  /** `writing-mode` of the element itself: the lines of a table cell on their side. */
  writingMode: string;
  /** Whether `text-align` was declared on the element itself (a margin box has its own default). */
  textAlignOwn: boolean;
  /** Size of an image, a table or a column: px, a percentage, `min(px, %)`, or null for `auto` and `none`. */
  width: number | { pct: number; px?: number } | null;
  height: number | null;
  maxWidth: number | { pct: number } | null;
  maxHeight: number | null;
  /** `aspect-ratio` of an image: width over height, or null for `auto` (the image's own). */
  aspectRatio: number | null;
  /** The part of the side margins that leans on the width of the place (`margin-left: calc(50% - 20px)`), percent: of what floats, and of an image. */
  marginLeftPct: number; marginRightPct: number;
  /** An image: what is cut off it (`object-view-box: inset()`), top, right, bottom, left, in percent or px of its own size; and how it is turned. */
  viewBox: readonly ({ pct: number } | number)[] | null;
  rotate: number; scale: readonly [number, number];
  /** Of an image: `opacity`, and `filter: grayscale() brightness()`. */
  fade: number; tone: Tone | null;
  /** `shape-outside: inset(<top> 0 0 0)` of what floats, px. */
  shapeTop: number;
  shapeSides?: Sides2;
  /** `--pagehtml-wrap: both`. Not inherited. */
  wrapBoth?: true;
  /** `shape-outside: polygon(…) content-box`. */
  shape: Shape | null;
  /** `margin-left: auto` and `margin-right: auto`, which place a table; the margin itself is 0. */
  marginLeftAuto: boolean; marginRightAuto: boolean;
  /** `table-layout`. */
  tableLayout: 'auto' | 'fixed';
  /** `border-spacing` of a table: between columns, and between rows, px. Inherited. */
  borderSpacing: [number, number];
  /** `border-collapse: collapse`: two cells share the line between them. Inherited. */
  collapse: boolean;
  /** The borders of a cell or a paragraph, as computed: width in px, style and color as written. */
  borderTop: BorderSide; borderRight: BorderSide; borderBottom: BorderSide; borderLeft: BorderSide;
  /** Columns: `column-count`, or null for auto; `column-gap` in px, or null for normal (1em). Not inherited. */
  columnCount: number | null;
  columnGap: number | null;
  /** `--pagehtml-column-widths`: each column's width and the gap after it, in turns, px; or null. Not inherited. */
  columnWidths: readonly number[] | null;
  /** `column-rule`: the line between columns. Not inherited. */
  columnRule: BorderSide;
  /** `white-space`: `pre` around tabs only. Inherited. */
  whiteSpace: 'normal' | 'pre';
  /** `--pagehtml-tab-stops`: the paragraph's stops, in px from the start edge of its column or cell. Inherited, as a custom property is. */
  tabStops: readonly TabStop[];
  /** `--pagehtml-line-height-min`: no line of the paragraph is lower than this, px; 0 for none. Inherited. */
  lineMin: number;
  /** `--pagehtml-line-height-fit`: how much of a line must be on a page for it to stand at its foot; null, all of it. Inherited. */
  lineFit: { factor: number } | { px: number } | null;
  /** `line-height-step`: every line is as high as a whole number of these, px; 0: no grid. Inherited. */
  lineStep: number;
  /** `line-snap: baseline`: the baselines stand on the grid. Inherited. */
  lineSnap: boolean;
  /** The style of the element that made the line grid (`line-grid: create`), or of the root. What is in it takes it over. */
  grid: Computed | null;
  /** `text-autospace`: beside which letters there is room; `hanging-punctuation: allow-end`; `word-break: break-all`; `line-break: anywhere`. All inherited. */
  autospace: 'none' | 'alpha' | 'digits' | 'both'; hangEnd: boolean; /** `first`, `force-end` and `last`, those that are said. */ hanging: string; hangPart: number | 'auto'; breakAll: boolean; breakAnywhere: boolean; /** `overflow-wrap: break-word`: a word wider than its line is broken where the line ends. */ breakWords: boolean;
  /** `text-justify: inter-character`: a justified line is filled between its letters too. Inherited. */
  textJustify: 'auto' | 'inter-character';
  /** `text-align-last`: the last line, and one before a forced break: filled as the others, or in the middle. Inherited. */
  alignLast: 'auto' | 'justify' | 'center';
  /** `--pagehtml-kashida`: how much of what a line lacks goes into its Arabic words. Inherited. */
  kashida: 'none' | 'low' | 'medium' | 'high';
  /** `--pagehtml-wide-letters: auto`. Inherited. */
  wideLetters: boolean;
  /** `--pagehtml-word-space-max` in px (0: none), the widest a space of a justified line is before its letters take some of what it lacks, and `--pagehtml-letter-space-max`, the most each takes. Inherited. */
  wordMax: number; letterMax: number;
  /** `--pagehtml-word-space-min`: the part of its width a space of a justified line may shrink to; null, as the breaking has it. Inherited. */
  wordMin: number | null;
  /** `--pagehtml-last-line-min` in px (0: none), the least the last line of a paragraph should be long. Inherited. */
  lastMin: number;
  /** `--pagehtml-opening-word`: how many lines the first word of the paragraph holds, its own with them, and the room after it in px. */
  opening: { lines: number; gap?: number } | null;
  /** `--pagehtml-table-fit: shrink`, on a table: the least share of their size its letters may come to. Not inherited. */
  tableFit?: number;
  /** `--pagehtml-opening-align: top`, on a box that floats: its first letters are as high as those of the line beside it. Not inherited. */
  openTop?: true;
  /** `footnote-display` (GCPM 3), on a footnote. Not inherited. */
  noteRun?: 'compact' | 'inline';
  /** `--pagehtml-note-area`, on a footnote. Not inherited. */
  noteArea?: string;
  /** `--pagehtml-line-count: none`: its lines are not counted where the page numbers them. Inherited. */
  uncounted: boolean;
  /** `--pagehtml-mirror-margins: auto`: its left and right margins change places on the other side of the leaf. Inherited. */
  mirror: boolean;
  /** `hyphenate-limit-lines` (0: no limit), `hyphenate-limit-zone` in px, and `--pagehtml-hyphenate-caps: none`. Inherited. */
  hyphenLines: number; hyphenZone: number; hyphenCaps: boolean;
  /** `tab-size` in px: the stops there are after those. Null: the file does not say (half an inch is taken, and a check says so). Inherited. */
  tabSize: number | null;
  /** `counter-reset`, `counter-increment` and `counter-set`. Not inherited. */
  counterReset: readonly CounterOp[]; counterIncrement: readonly CounterOp[]; counterSet: readonly CounterOp[];
  listStylePosition: 'inside' | 'outside';
  /** Where a table's caption stands (`caption-side`). Inherited. */
  captionSide: 'top' | 'bottom';
}

export interface BorderSide { width: number; style: string; color: string }

/**
 * A border's used width: 0 when its style is none or hidden; otherwise
 * its width rounded down to a whole px, and at least 1px, as browsers draw a border at one
 * device pixel per px (CSS Values 4, "snap as a border width").
 */
export function borderWidth(b: BorderSide): number {
  if (b.style === 'none' || b.style === 'hidden' || b.width <= 0) return 0;
  return Math.max(1, Math.floor(b.width + 1e-6));
}

/** The border styles of the format; `none` and `hidden` draw nothing. */
export const BORDER_STYLES = new Set(['none', 'hidden', 'solid', 'double', 'dotted', 'dashed']);
/** How a border is drawn: in the format's own styles, solid for the rest. */
export const drawnStyle = (style: string) => (style === 'double' || style === 'dotted' || style === 'dashed' ? style : undefined);

/** A frame around words: width, style and color; '' for none, null for what is not one. */
function outlineOf(v: string, len: (v: string) => number | null, from: BorderSide = NO_BORDER): BorderSide | null {
  let { width, style, color } = from;
  for (const t of v.split(/\s+(?![^(]*\))/)) {
    if (/^(none|dotted|dashed|solid|double)$/.test(t)) style = t;
    else if (/^[\d.]/.test(t)) { const l = len(t); if (l === null) return null; width = l; }
    else if (/^(thin|medium|thick)$/.test(t)) width = t === 'thin' ? 1 : t === 'medium' ? 3 : 5;
    else color = t;
  }
  return { width, style, color };
}
const outlineText = ({ width, style, color }: BorderSide) => (style === 'none' || !width ? undefined : `${+width.toFixed(4)}px ${style} ${color}`);

const NO_BORDER: BorderSide = { width: 3, style: 'none', color: 'currentcolor' };

/** `hanging-punctuation`: what it says, each once; undefined when it is not in the format. */
export function parseHanging(v: string): string[] | undefined {
  if (v === 'none') return [];
  const all = v.trim().split(/\s+/), ends = all.filter((x) => x.endsWith('-end')).length;
  return all.every((x, i) => /^(first|last|force-end|allow-end)$/.test(x) && all.indexOf(x) === i) && ends < 2 ? all.sort() : undefined;
}
/** `--pagehtml-hanging-part`: how much of a mark hangs, of 1. */
export const parseHangingPart = (v: string): number | 'auto' | undefined => (v === 'auto' ? v : /^\d+(\.\d+)?%$/.test(v) && parseFloat(v) <= 100 ? parseFloat(v) / 100 : undefined);
const INHERITED = new Set(['autospace', 'hangEnd', 'hanging', 'hangPart', 'breakAll', 'breakAnywhere', 'breakWords', 'lineStep', 'lineSnap', 'grid', 'textJustify', 'alignLast', 'kashida', 'wideLetters', 'wordMax', 'letterMax', 'lastMin', 'wordMin', 'lineFit', 'uncounted', 'mirror', 'hyphenLines', 'hyphenZone', 'hyphenCaps', 'direction', 'lang', 'hyphens', 'fontFamily', 'fontSize', 'fontWeight', 'fontStyle', 'fontKerning', 'letterSpacing', 'caps', 'stretch', 'shadow', 'stroke', 'joins', 'figures', 'sets', 'marks', 'marksUnder', 'lineHeight', 'lineMin', 'textAlign', 'textIndent', 'orphans', 'widows', 'color', 'listStyleType', 'listStylePosition', 'captionSide', 'whiteSpace', 'tabStops', 'tabSize', 'lineBreaking', 'textDecoration', 'borderSpacing', 'collapse']);

const AUTOSPACE: Record<string, Computed['autospace']> = { 'no-autospace': 'none', normal: 'both', 'ideograph-alpha': 'alpha', 'ideograph-numeric': 'digits', 'ideograph-alpha ideograph-numeric': 'both' };
export const INITIAL: Computed = {
  display: 'inline', direction: 'ltr', lang: '', fontFamily: ['serif'], fontSize: 16, fontWeight: 400, fontStyle: 'normal', fontKerning: 'auto', letterSpacing: 0, stretch: 1, rise: 0,
  autospace: 'none', hangEnd: false, hanging: '', hangPart: 1, breakAll: false, breakAnywhere: false, breakWords: false, lineStep: 0, lineSnap: false, grid: null, textJustify: 'auto', alignLast: 'auto', kashida: 'none', wideLetters: false, wordMax: 0, letterMax: 0, lastMin: 0, wordMin: null, opening: null, uncounted: false, mirror: false, hyphenLines: 0, hyphenZone: 0, hyphenCaps: true,
  lineHeight: { factor: 1.2, normal: true }, lineMin: 0, lineFit: null, textAlign: 'start', textIndent: 0,
  marginTop: 0, marginRight: 0, marginBottom: 0, marginLeft: 0, paddingTop: 0, paddingRight: 0, paddingBottom: 0, paddingLeft: 0,
  breakBefore: 'auto', breakAfter: 'auto', breakInside: 'auto', orphans: 2, widows: 2, verticalAlign: 'baseline',
  borderTop: NO_BORDER, borderRight: NO_BORDER, borderBottom: NO_BORDER, borderLeft: NO_BORDER,
  columnCount: null, columnGap: null, columnWidths: null, columnRule: NO_BORDER,
  textDecoration: 'none', color: '#000', backgroundColor: 'transparent', listStyleType: 'disc', lineBreaking: 'optimal', hyphens: 'manual', float: 'none',
  content: 'normal', stringSet: 'none', page: 'auto', verticalAlignRaw: '', writingMode: '', textAlignOwn: false,
  width: null, height: null, maxWidth: null, maxHeight: null, aspectRatio: null, marginLeftPct: 0, marginRightPct: 0, viewBox: null, absolute: false, flow: null, shape: null, fade: 1, tone: null, placeX: { from: 'column', at: 0 }, placeY: { from: 'paragraph', at: 0 }, zIndex: 0, minHeight: 0, clip: false, alignContent: 'start', rotate: 0, scale: [1, 1], shapeTop: 0, borderSpacing: [0, 0], collapse: false, marginLeftAuto: false, marginRightAuto: false, tableLayout: 'auto',
  whiteSpace: 'normal', tabStops: [], tabSize: null, counterReset: [], counterIncrement: [], counterSet: [], listStylePosition: 'outside', captionSide: 'top',
};

/** The browser's default style for the profile's elements (from the HTML standard's rendering section). */
export const UA_CSS = `
html, body, p, div, section, article, aside, nav, header, footer, main, blockquote, figure, figcaption, address,
ol, ul, h1, h2, h3, h4, h5, h6, table, thead, tbody, tfoot, tr, td, th, caption, hr, dl, dt, dd { display: block; }
li { display: list-item; }
head, style, script, title, meta, link, template { display: none; }
body { margin: 8px; }
p, blockquote, figure, dl { margin-block: 1em; }
blockquote, figure { margin-inline: 40px; }
h1 { font-size: 2em; margin-block: 0.67em; font-weight: bold; }
h2 { font-size: 1.5em; margin-block: 0.83em; font-weight: bold; }
h3 { font-size: 1.17em; margin-block: 1em; font-weight: bold; }
h4 { margin-block: 1.33em; font-weight: bold; }
h5 { font-size: 0.83em; margin-block: 1.67em; font-weight: bold; }
h6 { font-size: 0.67em; margin-block: 2.33em; font-weight: bold; }
ol, ul { margin-block: 1em; padding-inline-start: 40px; }
ol { list-style-type: decimal; }
ul { list-style-type: disc; }
li ol, li ul { margin-block: 0; }
/* Tables (HTML, "Tables"): the rows' cells stand in the middle of their row. */
table { border-spacing: 2px; text-indent: 0; }
caption { text-align: center; }
td, th { padding: 1px; vertical-align: inherit; }
thead, tbody, tfoot, tr { vertical-align: middle; }
th { font-weight: bold; text-align: center; }
tr { break-inside: avoid; }
strong, b { font-weight: bolder; }
em, i { font-style: italic; }
u { text-decoration: underline; }
s { text-decoration: line-through; }
sub { vertical-align: sub; font-size: smaller; }
sup { vertical-align: super; font-size: smaller; }
mark { background-color: yellow; }
/* No line for ins and del here: theirs is no part of the text's look (linesDrawn). */
[hidden] { display: none; }
[dir="rtl"] { direction: rtl; }
[dir="ltr"] { direction: ltr; }
`;

/** The sign of a note is no part of the sentence it stands in. A browser has to be told. */
export const CALLS_CSS = 'a[role="doc-noteref"] { unicode-bidi: isolate; }';

/**
 * What every file of ours says first: the format has no defaults of its own, and what a browser would
 * do is not what we mean. Written out, a file looks the same to whoever reads it. On the root, so
 * that it holds for what stands in the margins of the page too.
 */
export const BASE_CSS = `html { font-kerning: none; line-height: 1.2; tab-size: 36pt; }
img { max-width: 100%; }
${CALLS_CSS}`;

const UNITS: Record<string, number> = { px: 1, pt: PX_PER_PT, pc: 16, mm: PX_PER_MM, cm: PX_PER_MM * 10, in: 96, q: PX_PER_MM / 4 };

/** A length in px; `em` is the font size it is relative to. Null when it is not a length. */
export function length(v: string, em: number, rootEm = 16): number | null {
  v = v.trim().toLowerCase();
  if (v === '0') return 0;
  const m = v.match(/^(-?[\d.]+)(px|pt|pc|mm|cm|in|q|em|rem|ex|%)?$/);
  if (!m) return null;
  const n = +m[1];
  const u = m[2];
  if (!u) return null;
  if (u === 'em') return n * em;
  if (u === 'rem') return n * rootEm;
  if (u === 'ex') return n * em * 0.5;
  if (u === '%') return null;
  return n * UNITS[u];
}

const SIZE_KEYWORDS: Record<string, number> = { 'xx-small': 9, 'x-small': 10, small: 13, medium: 16, large: 18, 'x-large': 24, 'xx-large': 32 };

function fontSize(v: string, parent: number): number | null {
  v = v.trim().toLowerCase();
  if (v in SIZE_KEYWORDS) return SIZE_KEYWORDS[v];
  if (v === 'smaller') return parent / 1.2;
  if (v === 'larger') return parent * 1.2;
  const pct = v.match(/^([\d.]+)%$/);
  if (pct) return (parent * +pct[1]) / 100;
  return length(v, parent);
}

function fontWeight(v: string, parent: number): number | null {
  if (v === 'normal') return 400;
  if (v === 'bold') return 700;
  // CSS Fonts 4, relative weights.
  if (v === 'bolder') return parent < 350 ? 400 : parent < 550 ? 700 : 900;
  if (v === 'lighter') return parent < 550 ? 100 : parent < 750 ? 400 : 700;
  return /^\d+$/.test(v) ? +v : null;
}


/** Shorthands and logical properties, expanded to the longhands Computed holds. Direction must be known. */
export function expand(d: Declaration, dir: 'rtl' | 'ltr'): Declaration[] {
  const { property: p, value, important } = d;
  const one = (property: string, v: string): Declaration => ({ property, value: v, important });
  const sides = (prefix: string, v: string) => {
    const vs = v.split(/\s+(?![^(]*\))/);
    const [t, r = t, b = t, l = r] = vs;
    return [one(`${prefix}-top`, t), one(`${prefix}-right`, r), one(`${prefix}-bottom`, b), one(`${prefix}-left`, l)];
  };
  const start = dir === 'rtl' ? 'right' : 'left';
  const end = dir === 'rtl' ? 'left' : 'right';
  for (const box of ['margin', 'padding']) {
    if (p === box) return sides(box, value);
    if (p === `${box}-block`) { const [a, b = a] = value.split(/\s+/); return [one(`${box}-top`, a), one(`${box}-bottom`, b)]; }
    if (p === `${box}-inline`) { const [a, b = a] = value.split(/\s+/); return [one(`${box}-${start}`, a), one(`${box}-${end}`, b)]; }
    if (p === `${box}-block-start`) return [one(`${box}-top`, value)];
    if (p === `${box}-block-end`) return [one(`${box}-bottom`, value)];
    if (p === `${box}-inline-start`) return [one(`${box}-${start}`, value)];
    if (p === `${box}-inline-end`) return [one(`${box}-${end}`, value)];
  }
  if (p === 'font') {
    // [style] [weight] size[/line-height] family
    const m = value.match(/^((?:(?:italic|oblique|normal|bold|bolder|lighter|\d{3})\s+)*)([\d.]+\w*%?|[a-z-]+)(?:\s*\/\s*([\d.]+\w*%?|normal))?\s+(.+)$/i);
    if (!m) return [d];
    // The shorthand sets every font property it does not name to its initial value (CSS
    // Fonts 4, §2.8), font-kerning to auto among them: a sheet that wants kerning off writes
    // font-kerning: none after it.
    const out = [one('font-size', m[2]), one('font-family', m[4]), one('line-height', m[3] ?? 'normal'), one('font-style', 'normal'), one('font-weight', 'normal'), one('font-kerning', 'auto')];
    for (const w of m[1].trim().split(/\s+/).filter(Boolean)) out.push(/italic|oblique/.test(w) ? one('font-style', 'italic') : one('font-weight', w));
    return out;
  }
  // Borders: to border-<side>-width, -style and -color.
  const SIDES = ['top', 'right', 'bottom', 'left'];
  const logical: Record<string, string[]> = { block: ['top', 'bottom'], inline: [start, end], 'block-start': ['top'], 'block-end': ['bottom'], 'inline-start': [start], 'inline-end': [end] };
  const bm = p.match(/^border(?:-(top|right|bottom|left|block|inline|block-start|block-end|inline-start|inline-end))?(?:-(width|style|color))?$/);
  if (bm && p !== 'border-spacing') {
    const [, side, part] = bm;
    const which = !side ? SIDES : logical[side] ?? [side];
    if (part) {
      if (!side) return sides(`border-${part}`, value).map((x) => ({ ...x, property: x.property.replace(/^border-(\w+)-(\w+)$/, 'border-$2-$1') }));
      const vs = value.split(/\s+(?![^(]*\))/);
      return which.map((w, i) => one(`border-${w}-${part}`, side === 'block' || side === 'inline' ? vs[i] ?? vs[0] : value));
    }
    // A shorthand: width, style and color in any order; what it leaves out goes back to its initial value.
    let width = 'medium', style = 'none', color = 'currentcolor';
    for (const t of value.split(/\s+(?![^(]*\))/)) {
      if (/^(none|hidden|dotted|dashed|solid|double|groove|ridge|inset|outset)$/.test(t)) style = t;
      else if (/^(thin|medium|thick)$/.test(t) || /^-?[\d.]/.test(t)) width = t;
      else color = t;
    }
    return which.flatMap((w) => [one(`border-${w}-width`, width), one(`border-${w}-style`, style), one(`border-${w}-color`, color)]);
  }
  // The line between columns, a shorthand as a border's.
  if (p === 'column-rule') return expand({ ...d, property: 'border-top' }, dir).map((x) => ({ ...x, property: x.property.replace('border-top', 'column-rule') }));
  if (p === 'font-variant') {
    const of = (re: RegExp) => value.split(/\s+/).filter((t) => re.test(t)).join(' ') || 'normal';
    return [one('font-variant-caps', /\bsmall-caps\b/.test(value) ? 'small-caps' : 'normal'), one('font-variant-ligatures', value.trim() === 'none' ? 'none' : of(/ligatures$|contextual$/)), one('font-variant-numeric', of(/-nums$/))];
  }
  if (p === 'list-style') return [one('list-style-type', value.split(/\s+/).find((t) => !/^(inside|outside)$/.test(t)) ?? 'disc'), one('list-style-position', /\binside\b/.test(value) ? 'inside' : 'outside')];
  if (p === 'page-break-before') return [one('break-before', value === 'always' ? 'page' : value)];
  if (p === 'page-break-after') return [one('break-after', value === 'always' ? 'page' : value)];
  if (p === 'page-break-inside') return [one('break-inside', value)];
  return [d];
}

/** Properties the profile accepts without computing them yet (later stages), so they are not reported as unknown. */
const LATER = new Set(['object-fit', 'flex', 'align-items', 'min-width', 'font-variant-numeric', 'word-spacing', 'hyphens', 'background', 'font-kerning', 'font-synthesis']);

export interface Element extends SelectorElement {
  children: (Element | string)[];
  /** The parsed node it was made from, and for each child its index among the node's children (comments count there). */
  src?: unknown;
  srcIndex?: number[];
}

/** Where the rules of `::marker` are in the index. */
const MARKER = '::marker';
/** A sheet's selectors by what the element itself must have: `#id`, else `.class`, else its tag, else `*`. */
type RuleIndex = Map<string, { rule: number; selector: Selector }[]>;

/**
 * A Word file becomes a class for every look, and tens of thousands of spans: each element
 * is held only against the rules that name something it has.
 */
function indexOf(sheet: Stylesheet): RuleIndex {
  const out: RuleIndex = new Map();
  sheet.rules.forEach((r, rule) => {
    for (const selector of r.selectors) {
      const c = selector.parts[0].compound;
      const key = selector.marker ? MARKER : c.id ? `#${c.id}` : c.classes.length ? `.${c.classes[0]}` : c.tag ?? '*';
      (out.get(key) ?? out.set(key, []).get(key)!).push({ rule, selector });
    }
  });
  return out;
}

/** Whether an element that is hidden can be shown for whoever edits it: elements of text alone. A hidden row, note or comment stays out. */
const shows = (el: Element): boolean => /^(p|h[1-6]|blockquote|ul|ol|li)$/.test(el.tag) || INLINE_TEXT.test(el.tag);
const INLINE_TEXT = /^(span|a|b|i|u|s|em|strong|mark|small|sub|sup|bdi|bdo|ins|del|code|cite|q|abbr|dfn|kbd|samp|var|time|ruby)$/;

export class Cascade {
  private sheets: { sheet: Stylesheet; origin: 0 | 1; index: RuleIndex }[];
  report = new Map<string, number>();

  /** What the stylesheet names once: colors and fonts. */
  readonly theme: Theme;

  constructor(authorCss: string[]) {
    this.theme = themeOf(authorCss);
    for (const n of this.theme.bad) this.report.set(`:root ${n}`, 1);
    const made = (css: string, origin: 0 | 1) => { const sheet = parseStylesheet(css); return { sheet, origin, index: indexOf(sheet) }; };
    this.sheets = [made(UA_CSS, 0), ...authorCss.map((css) => made(css, 1))];
    for (const { sheet, origin } of this.sheets) if (origin) for (const r of [...sheet.rules, ...sheet.pages, ...sheet.pages.flatMap((p) => p.boxes)]) if (r.declarations.some((d) => d.value.includes('var('))) r.declarations = this.answer(r.declarations);
    for (const { sheet } of this.sheets) for (const [k, n] of sheet.report) this.report.set(k, (this.report.get(k) ?? 0) + n);
  }

  get pages() { return this.sheets.flatMap((s) => s.sheet.pages); }
  get fontFaces() { return this.sheets.flatMap((s) => s.sheet.fontFaces); }

  /** With hidden text shown: the elements that hide it (ReadOptions.hidden). */
  showing?: WeakSet<object>;
  /** The element reckoned now shows its text though it hides it: `display: none` marks it, and it keeps what else is said of its display. */
  private bare = false;
  hides(el: Element): boolean { return !!this.showing?.has(el); }

  /** Set once the file is read: what the writer asks about is no news. */
  quiet = false;
  private bump(key: string) { if (!this.quiet) this.report.set(key, (this.report.get(key) ?? 0) + 1); }

  /** A property kept as one word of a style, or as nothing when it says what every text has. */
  private kept<K extends 'joins' | 'figures' | 'sets' | 'marks'>(c: Computed, k: K, v: Computed[K] | '' | null, property: string, said: string) { if (v === null) this.bump(`${property}: ${said}`); else if (v) c[k] = v as Computed[K]; else delete c[k]; }

  private answer(ds: Declaration[]): Declaration[] {
    return ds.flatMap((d) => { const a = answered(d, this.theme); if (!a) this.bump(`${d.property}: ${d.value}, which :root does not name`); return a ?? []; });
  }

  /** The style of an element's `::marker`, given the element's; null when no rule speaks of it. */
  marker(el: Element, of: Computed): Computed | null {
    if (!this.sheets.some((s) => s.index.has(MARKER))) return null;
    const d = this.declared(el, true);
    return d.length ? this.computeDeclarations(d, of) : null;
  }

  /** Declarations that apply to an element, or to its `::marker`, lowest priority first. */
  declared(el: Element, marker = false): Declaration[] {
    const found: { d: Declaration; rank: number[] }[] = [];
    const classes = el.attrs.class ? new Set(el.attrs.class.split(/\s+/)) : [];
    for (const { sheet, origin, index } of this.sheets) {
      // The rules that match, each with the highest specificity among its selectors that do.
      const hit = new Map<number, number>();
      const look = (key: string) => {
        for (const { rule, selector } of index.get(key) ?? []) if (!!selector.marker === marker && selector.specificity > (hit.get(rule) ?? -1) && matches(selector, el)) hit.set(rule, selector.specificity);
      };
      if (marker) look(MARKER);
      else {
        look('*');
        look(el.tag);
        if (el.attrs.id) look(`#${el.attrs.id}`);
        for (const k of classes) look(`.${k}`);
      }
      for (const [k, spec] of [...hit].sort((a, b) => a[0] - b[0])) {
        const rule = sheet.rules[k];
        for (const d of rule.declarations) found.push({ d, rank: [d.important ? 1 : 0, origin, spec, rule.order] });
      }
    }
    if (el.attrs.style && !marker) for (const d of el.attrs.style.includes('var(') ? this.answer(parseDeclarations(el.attrs.style)) : parseDeclarations(el.attrs.style)) found.push({ d, rank: [d.important ? 1 : 0, 1, 1e9, 0] });
    found.sort((a, b) => a.rank[0] - b.rank[0] || a.rank[1] - b.rank[1] || a.rank[2] - b.rank[2] || a.rank[3] - b.rank[3]);
    return found.map((f) => f.d);
  }

  private memo = new WeakMap<Element, Computed>();

  /** The computed style of `el`, given its parent's (an element always gets the same parent style). */
  compute(el: Element, parent: Computed | null): Computed {
    const hit = this.memo.get(el);
    if (hit) return hit;
    this.bare = !!this.showing && shows(el);
    let c = this.computeUncached(el, parent);
    this.bare = false;
    if (c.hidden) this.showing?.add(el);
    // Hidden text, for whoever edits it: it is laid out as if nothing hid it.
    if (parent?.hidden && !c.hidden) c = { ...c, hidden: true };
    this.memo.set(el, c);
    return c;
  }

  private computeUncached(el: Element, parent: Computed | null): Computed {
    const all = this.declared(el);
    if (all.some((d) => d.property === 'unicode-bidi') && !(el.tag === 'a' && (el.attrs.role === 'doc-noteref' || el.attrs.href?.startsWith('#')))) this.bump('unicode-bidi on what is no call of a note');
    return this.computeDeclarations(all, parent, el.attrs.lang);
  }

  /**
   * The computed style from declarations, lowest priority first, given the parent's: for
   * an element, and for the page and its margin boxes, which inherit from the root element.
   */
  computeDeclarations(decls: Declaration[], parent: Computed | null, lang?: string): Computed {
    const base = parent ?? INITIAL;
    const c: Computed = { ...INITIAL };
    for (const k of INHERITED) (c as unknown as Record<string, unknown>)[k] = (base as unknown as Record<string, unknown>)[k];
    if (lang) c.lang = lang;
    // Direction first: logical margins depend on it.
    for (const d of decls) if (d.property === 'direction' && (d.value === 'rtl' || d.value === 'ltr')) c.direction = d.value;
    // Font size next: em lengths depend on it.
    for (const d of decls) {
      if (d.property === 'font-size') { const v = fontSize(d.value, base.fontSize); if (v !== null) c.fontSize = v; }
      if (d.property === 'font') for (const e of expand(d, c.direction)) if (e.property === 'font-size') { const v = fontSize(e.value, base.fontSize); if (v !== null) c.fontSize = v; }
    }
    const em = c.fontSize;
    const len = (v: string) => length(v, em);
    const own: Decorating = { line: [] };
    let makes = !parent;
    for (const d0 of decls) {
      for (const d of expand(d0, c.direction)) {
        const v = d.value.trim();
        if (v === 'inherit') {
          const k = camel(d.property);
          if (k in base) (c as unknown as Record<string, unknown>)[k] = (base as unknown as Record<string, unknown>)[k];
          // A cell's vertical-align: inherit (the UA sheet) takes its row's middle, which only the raw value holds.
          if (k === 'verticalAlign') c.verticalAlignRaw = base.verticalAlignRaw;
          continue;
        }
        switch (d.property) {
          case 'display': if (this.bare) { if (v === 'none') { c.hidden = true; break; } delete c.hidden; } if (v === 'block' || v === 'inline' || v === 'list-item' || v === 'none') c.display = v; else if (/^table(-(row|cell|column)(-group)?|-(header|footer)-group)?$/.test(v)) c.display = 'block'; else this.bump(`display: ${v}`); break;
          case 'direction': case 'font-size': break;
          // Said for browsers: a note's call is isolated here with or without it, and nothing else is.
          case 'unicode-bidi': if (v !== 'isolate') this.bump(`unicode-bidi: ${v}`); break;
          case 'border-spacing': {
            const parts = v.split(/\s+/).map(len);
            if (parts.length && parts.length <= 2 && parts.every((x) => x !== null && x >= 0)) c.borderSpacing = [parts[0]!, parts[parts.length - 1]!];
            else this.bump(`border-spacing: ${v}`);
            break;
          }
          case 'font-family': c.fontFamily = familiesOf(v); break;
          case 'font-weight': { const w = fontWeight(v, base.fontWeight); if (w !== null) c.fontWeight = w; break; }
          case 'font-style': c.fontStyle = v === 'normal' ? 'normal' : 'italic'; break;
          case 'font-kerning': if (v === 'none') c.fontKerning = 'none'; else if (v === 'auto' || v === 'normal') c.fontKerning = 'auto'; else this.bump(`font-kerning: ${v}`); break;
          case 'letter-spacing': { const l = v === 'normal' ? 0 : len(v); if (l !== null) c.letterSpacing = l; else this.bump(`letter-spacing: ${v}`); break; }
          case 'line-height': {
            if (v === 'normal') c.lineHeight = { factor: 1.2, normal: true };
            else if (/^[\d.]+$/.test(v)) c.lineHeight = { factor: +v };
            else if (/%$/.test(v)) c.lineHeight = { px: (parseFloat(v) / 100) * em };
            else { const l = len(v); if (l !== null) c.lineHeight = { px: l }; }
            break;
          }
          case 'text-align': if (['start', 'end', 'left', 'right', 'center', 'justify'].includes(v)) { c.textAlign = v as Computed['textAlign']; c.textAlignOwn = true; } break;
          case 'text-indent': { const l = len(v); if (l !== null) c.textIndent = l; else this.bump(`text-indent: ${v}`); break; }
          case 'margin-top': case 'margin-right': case 'margin-bottom': case 'margin-left':
          case 'padding-top': case 'padding-right': case 'padding-bottom': case 'padding-left': {
            const share = /^margin-(left|right)$/.test(d.property) ? shared(v, len) : null;
            const l = v === 'auto' ? 0 : share ? share.px : len(v);
            if (l !== null) (c as unknown as Record<string, number>)[camel(d.property)] = l;
            else this.bump(`${d.property}: ${v}`);
            if (d.property === 'margin-left') c.marginLeftPct = share?.pct ?? 0;
            if (d.property === 'margin-right') c.marginRightPct = share?.pct ?? 0;
            if (d.property === 'margin-left') c.marginLeftAuto = v === 'auto';
            if (d.property === 'margin-right') c.marginRightAuto = v === 'auto';
            break;
          }
          case 'break-before': c.breakBefore = v; break;
          case 'break-after': c.breakAfter = v; break;
          case 'break-inside': c.breakInside = v; break;
          case 'orphans': c.orphans = +v || 2; break;
          case 'widows': c.widows = +v || 2; break;
          case 'writing-mode': c.writingMode = v.toLowerCase(); break;
          case 'vertical-align': c.verticalAlign = v === 'super' || v === 'sub' ? v : 'baseline'; c.verticalAlignRaw = v; c.rise = /^[-+.\d]/.test(v) ? len(v) ?? 0 : 0; break;
          case 'text-transform': if (v === 'uppercase') c.caps = 'upper'; else { if (c.caps === 'upper') delete c.caps; if (v !== 'none') this.bump(`text-transform: ${v}`); } break;
          case 'font-variant-caps': if (v === 'small-caps') { if (c.caps !== 'upper') c.caps = 'small'; } else { if (c.caps === 'small') delete c.caps; if (v !== 'normal') this.bump(`font-variant-caps: ${v}`); } break;
          case '--pagehtml-letter-width': { const w = v === 'none' ? 1 : /^\d*\.?\d+%$/.test(v) ? parseFloat(v) / 100 : 0; if (w > 0) c.stretch = w; else this.bump(`--pagehtml-letter-width: ${v}`); break; }
          case 'outline': case 'outline-width': case 'outline-style': case 'outline-color': {
            const o = outlineOf(v, len, d.property === 'outline' ? undefined : c.outlineParts), said = o && outlineText(o);
            if (!o) { this.bump(`${d.property}: ${v}`); break; }
            c.outlineParts = o;
            if (said) c.outline = said; else delete c.outline;
            break;
          }
          case 'text-shadow': { const o = shadowOf(v, len); if (o === null) this.bump(`text-shadow: ${v}`); else if (o) c.shadow = o; else delete c.shadow; break; }
          case '-webkit-text-stroke': { const o = strokeOf(v, len); if (o === null) this.bump(`-webkit-text-stroke: ${v}`); else if (o) c.stroke = o; else delete c.stroke; break; }
          case 'font-variant-ligatures': this.kept(c, 'joins', joinsOf(v), d.property, v); break;
          case 'font-variant-numeric': this.kept(c, 'figures', figuresOf(v), d.property, v); break;
          case 'font-feature-settings': this.kept(c, 'sets', setsOf(v), d.property, v); break;
          case 'text-emphasis-style': this.kept(c, 'marks', marksOf(v), d.property, v); break;
          case 'text-emphasis-position': if (/^(over|under)( right)?$|^right (over|under)$/.test(v)) { if (v.includes('under')) c.marksUnder = true; else delete c.marksUnder; } else this.bump(`${d.property}: ${v}`); break;
          case 'content': c.content = v; break;
          case 'string-set': c.stringSet = v; break;
          case 'page': c.page = /^[A-Za-z_][\w-]*$/.test(v) ? v : 'auto'; break;
          // An element's line goes on under what is in it, whatever that says of its own (CSS Text Decoration 3, §2.1).
          case 'text-decoration': case 'text-decoration-line': case 'text-decoration-style': case 'text-decoration-color': case 'text-decoration-thickness': case 'text-decoration-skip-spaces': {
            const em1 = (t: string) => { const l = /%$/.test(t) ? parseFloat(t) / 100 : len(t); return l === null ? null : /%$/.test(t) ? l : l / em; };
            if (!decorate(own, d.property, v, em1)) this.bump(`${d.property}: ${v}`);
            c.textDecoration = decorated(base.textDecoration, own);
            break;
          }
          case 'color': c.color = v; break;
          case 'background-color': c.backgroundColor = v; break;
          case 'list-style-type':
            if (v === 'none' || v === 'disc') c.listStyleType = v;
            else if (COUNTER_STYLES.has(v)) c.listStyleType = v.replace('latin', 'alpha') as CounterStyle;
            // Not in the format: another bullet is a bullet, and a counter style nobody knows is decimal (CSS Counter Styles 3, §2).
            else { this.bump(`list-style-type: ${v}`); c.listStyleType = /^(circle|square)$|^["']/.test(v) ? 'disc' : 'decimal'; }
            break;
          case 'caption-side': if (v === 'top' || v === 'bottom') c.captionSide = v; else this.bump(`caption-side: ${v}`); break;
          case 'list-style-position': if (v === 'inside' || v === 'outside') c.listStylePosition = v; else this.bump(`list-style-position: ${v}`); break;
          case 'white-space': if (v === 'normal' || v === 'pre') c.whiteSpace = v; else this.bump(`white-space: ${v}`); break;
          case 'tab-size': { const l = len(v); if (l !== null && l >= 0) c.tabSize = l; else this.bump(`tab-size: ${v}`); break; }
          case '--pagehtml-column-widths': { const w = parseColumnWidths(v); if (w !== undefined) c.columnWidths = w; else this.bump(`--pagehtml-column-widths: ${v}`); break; }
          case '--pagehtml-line-height-fit': { const l = /^none$/i.test(v) ? null : /^\d*\.?\d+$/.test(v) && +v > 0 ? { factor: +v } : len(v); if (l === null && !/^none$/i.test(v) || typeof l === 'number' && l <= 0) this.bump(`--pagehtml-line-height-fit: ${v}`); else c.lineFit = typeof l === 'number' ? { px: l } : l; break; }
          case '--pagehtml-line-height-min': { const l = /^none$/i.test(v) ? 0 : len(v); if (l !== null && l >= 0) c.lineMin = l; else this.bump(`--pagehtml-line-height-min: ${v}`); break; }
          case 'line-snap': if (/^(none|baseline)$/.test(v)) c.lineSnap = v === 'baseline'; else this.bump(`line-snap: ${v}`); break;
          case 'line-grid': if (/^(match-parent|create)$/.test(v)) makes = v === 'create'; else this.bump(`line-grid: ${v}`); break;
          case 'line-height-step': { const l = len(v); if (l !== null && l >= 0) c.lineStep = l; else this.bump(`line-height-step: ${v}`); break; }
          case 'text-autospace': { const a = AUTOSPACE[v.split(/\s+/).sort().join(' ')]; if (a) c.autospace = a; else this.bump(`text-autospace: ${v}`); break; }
          case 'hanging-punctuation': { const h = parseHanging(v); if (h) { c.hangEnd = h.includes('allow-end'); c.hanging = h.filter((x) => x !== 'allow-end').join(' '); } else this.bump(`hanging-punctuation: ${v}`); break; }
          case '--pagehtml-hanging-part': { const p = parseHangingPart(v); if (p !== undefined) c.hangPart = p; else this.bump(`--pagehtml-hanging-part: ${v}`); break; }
          case 'word-break': if (v === 'normal' || v === 'break-all') c.breakAll = v !== 'normal'; else this.bump(`word-break: ${v}`); break;
          case 'overflow-wrap': if (v === 'normal' || v === 'break-word') c.breakWords = v !== 'normal'; else this.bump(`overflow-wrap: ${v}`); break;
          case 'line-break': if (v === 'auto' || v === 'anywhere') c.breakAnywhere = v !== 'auto'; else this.bump(`line-break: ${v}`); break;
          case 'text-justify': if (v === 'auto' || v === 'inter-word') c.textJustify = 'auto'; else if (v === 'inter-character') c.textJustify = v; else this.bump(`text-justify: ${v}`); break;
          case 'text-align-last': if (v === 'auto' || v === 'justify' || v === 'center') c.alignLast = v; else this.bump(`text-align-last: ${v}`); break;
          case '--pagehtml-wide-letters': if (v === 'auto' || v === 'none') c.wideLetters = v === 'auto'; else this.bump(`--pagehtml-wide-letters: ${v}`); break;
          case '--pagehtml-kashida': if (/^(none|low|medium|high)$/.test(v)) c.kashida = v as Computed['kashida']; else this.bump(`--pagehtml-kashida: ${v}`); break;
          case '--pagehtml-line-count': if (/^(auto|none)$/.test(v)) c.uncounted = v === 'none'; else this.bump(`--pagehtml-line-count: ${v}`); break;
          case '--pagehtml-flow': if (/^[A-Za-z_][\w-]*$/.test(v)) c.flow = v === 'none' ? null : v; else this.bump(`--pagehtml-flow: ${v}`); break;
          case '--pagehtml-mirror-margins': if (/^(auto|none)$/.test(v)) c.mirror = v === 'auto'; else this.bump(`--pagehtml-mirror-margins: ${v}`); break;
          case '--pagehtml-hyphenate-caps': if (/^(auto|none)$/.test(v)) c.hyphenCaps = v === 'auto'; else this.bump(`--pagehtml-hyphenate-caps: ${v}`); break;
          case 'hyphenate-limit-lines': if (v === 'no-limit') c.hyphenLines = 0; else if (/^[1-9]\d*$/.test(v)) c.hyphenLines = +v; else this.bump(`hyphenate-limit-lines: ${v}`); break;
          case '--pagehtml-gap-stretch-max': { const l = v === 'none' ? null : len(v); if (v === 'none' || (l !== null && l >= 0)) c.stretchMax = l; else this.bump(`--pagehtml-gap-stretch-max: ${v}`); break; }
          case 'footnote-display': if (v === 'compact' || v === 'inline') c.noteRun = v; else if (v === 'block') delete c.noteRun; else this.bump(`footnote-display: ${v}`); break;
          case '--pagehtml-note-area': { const n = v.toLowerCase(); if (n === 'footnote') delete c.noteArea; else if (AREA_NAME.test(n) && n !== 'none') c.noteArea = n; else this.bump(`--pagehtml-note-area: ${v}`); break; }
          case '--pagehtml-wrap': if (v === 'both') c.wrapBoth = true; else if (v === 'none') delete c.wrapBoth; else this.bump(`--pagehtml-wrap: ${v}`); break;
          case '--pagehtml-table-fit': { const n = tableFit(v); if (n) c.tableFit = n; else if (n === 0) delete c.tableFit; else this.bump(`--pagehtml-table-fit: ${v}`); break; }
          case '--pagehtml-opening-align': if (v === 'top') c.openTop = true; else if (v === 'none') delete c.openTop; else this.bump(`--pagehtml-opening-align: ${v}`); break;
          case '--pagehtml-opening-word': { const m = v.match(/^([2-9]|[1-9]\d)(?:\s+(\S+))?$/), gap = m?.[2] ? len(m[2]) : undefined; if (v === 'none') c.opening = null; else if (m && gap !== null && !((gap ?? 0) < 0)) c.opening = { lines: +m[1], ...(gap !== undefined ? { gap } : {}) }; else this.bump(`--pagehtml-opening-word: ${v}`); break; }
          case '--pagehtml-word-space-min': { const m = /^(\d+(?:\.\d+)?)%$/.exec(v); if (v === 'auto') c.wordMin = null; else if (m && +m[1] > 0 && +m[1] <= 100) c.wordMin = +m[1] / 100; else this.bump(`--pagehtml-word-space-min: ${v}`); break; }
          case '--pagehtml-word-space-max': { const l = v === 'none' ? 0 : len(v); if (l !== null && (l > 0 || v === 'none')) c.wordMax = l; else this.bump(`--pagehtml-word-space-max: ${v}`); break; }
          case '--pagehtml-last-line-min': { const l = v === 'none' ? 0 : len(v); if (l !== null && (l > 0 || v === 'none')) c.lastMin = l; else this.bump(`--pagehtml-last-line-min: ${v}`); break; }
          case '--pagehtml-letter-space-max': { const l = v === 'none' ? 0 : len(v); if (l !== null && l >= 0) c.letterMax = l; else this.bump(`--pagehtml-letter-space-max: ${v}`); break; }
          case 'hyphenate-limit-zone': { const l = len(v); if (l !== null && l >= 0) c.hyphenZone = l; else this.bump(`hyphenate-limit-zone: ${v}`); break; }
          case '--pagehtml-tab-stops': { const s = parseTabStops(v); if (s) c.tabStops = s; else this.bump(`--pagehtml-tab-stops: ${v}`); break; }
          case 'counter-reset': case 'counter-increment': case 'counter-set': {
            const ops = parseCounters(v, d.property === 'counter-increment' ? 1 : 0);
            if (ops) c[camel(d.property) as 'counterReset'] = ops; else this.bump(`${d.property}: ${v}`);
            break;
          }
          case 'hyphens': c.hyphens = v === 'auto' || v === 'none' ? v : 'manual'; break;
          case '--pagehtml-line-breaking': c.lineBreaking = v === 'greedy' ? 'greedy' : 'optimal'; break;
          case 'float': c.float = v; break;
          case 'shape-outside': { const shape = polygon(v, len), t = v === 'none' || shape ? { top: 0 } : insetTop(v, len); if (t) { c.shapeTop = t.top; c.shape = shape; if (t.sides) c.shapeSides = t.sides; else delete c.shapeSides; } else this.bump(`shape-outside: ${v}`); break; }
          case 'object-view-box': { const b = v === 'none' ? null : viewBox(v, len); if (b !== undefined) c.viewBox = b; else this.bump(`object-view-box: ${v}`); break; }
          case 'rotate': { const a = v === 'none' ? 0 : angle(v); if (a !== null) c.rotate = a; else this.bump(`rotate: ${v}`); break; }
          case 'opacity': { const o = shareIn(v); if (o !== null) c.fade = Math.min(1, o); else this.bump(`opacity: ${v}`); break; }
          case 'filter': { const t = v === 'none' ? null : toneOf(v); if (t !== undefined) c.tone = t; else this.bump(`filter: ${v}`); break; }
          case 'scale': { const s = v === 'none' ? [1, 1] as const : mirrored(v); if (s) c.scale = s; else this.bump(`scale: ${v}`); break; }
          case 'position': { const r = v.match(/^running\(\s*([A-Za-z_][\w-]*)\s*\)$/); c.absolute = v === 'absolute'; if (r) c.running = r[1]; else { delete c.running; if (v !== 'static' && !c.absolute) this.bump(`position: ${v}`); } break; }
          case '--pagehtml-place-x': case '--pagehtml-place-y': { const x = d.property === '--pagehtml-place-x', p = placeAt(v, x, len); if (!p) this.bump(`${d.property}: ${v}`); else if (x) c.placeX = p as Place['x']; else c.placeY = p as Place['y']; break; }
          case 'z-index': if (/^(auto|-?\d+)$/.test(v)) c.zIndex = parseInt(v) || 0; else this.bump(`z-index: ${v}`); break;
          case 'min-height': { const l = v === 'auto' ? 0 : len(v); if (l !== null && l >= 0) c.minHeight = l; else this.bump(`min-height: ${v}`); break; }
          case 'overflow': if (/^(visible|hidden)$/.test(v)) c.clip = v === 'hidden'; else this.bump(`overflow: ${v}`); break;
          case 'align-content': if (/^(normal|start|center|end|space-between)$/.test(v)) c.alignContent = v === 'normal' ? 'start' : v as 'start'; else this.bump(`align-content: ${v}`); break;
          case 'width': case 'max-width': {
            const k = d.property === 'width' ? 'width' : 'maxWidth';
            const pct = v.match(/^([\d.]+)%$/);
            // min(<length>, <percentage>): a table no wider than its place.
            const min = k === 'width' ? v.match(/^min\(\s*([^,%]+?)\s*,\s*([\d.]+)%\s*\)$/) : null, px = min && len(min[1]);
            if (v === 'auto' || v === 'none') c[k] = null;
            else if (min && px !== null) c.width = { pct: +min[2], px };
            else if (pct) c[k] = { pct: +pct[1] };
            else { const l = len(v); if (l !== null) c[k] = l; else this.bump(`${d.property}: ${v}`); }
            break;
          }
          case 'aspect-ratio': {
            const m = v.match(/^([\d.]+)(?:\s*\/\s*([\d.]+))?$/), r = m ? +m[1] / +(m[2] ?? 1) : NaN;
            // With `auto` in it an image keeps its own ratio (CSS Sizing 4, §5.1).
            if (/\bauto\b/.test(v)) c.aspectRatio = null;
            else if (r > 0 && Number.isFinite(r)) c.aspectRatio = r;
            else this.bump(`aspect-ratio: ${v}`);
            break;
          }
          case 'table-layout': if (v === 'auto' || v === 'fixed') c.tableLayout = v; else this.bump(`table-layout: ${v}`); break;
          case 'height': case 'max-height': {
            // A percentage of a height the flow does not fix is auto (CSS 2.1 §10.5).
            const k = d.property === 'height' ? 'height' : 'maxHeight';
            if (v === 'auto' || v === 'none' || /%$/.test(v)) c[k] = null;
            else { const l = len(v); if (l !== null) c[k] = l; else this.bump(`${d.property}: ${v}`); }
            break;
          }
          // Columns: a count; a width (column-width) is not in the format yet.
          case 'columns': case 'column-count': {
            const parts = v.split(/\s+/);
            const n = parts.find((x) => /^\d+$/.test(x));
            if (parts.some((x) => x !== 'auto' && !/^\d+$/.test(x))) this.bump(`column-width: ${v}`);
            c.columnCount = n && +n >= 1 ? +n : null;
            break;
          }
          case 'column-gap': {
            if (v === 'normal') { c.columnGap = null; break; }
            const l = len(v);
            if (l !== null && l >= 0) c.columnGap = l; else this.bump(`column-gap: ${v}`);
            break;
          }
          case 'column-span': case 'column-fill': case 'column-width':
            if (!(d.property === 'column-span' && v === 'none') && !(d.property === 'column-fill' && v === 'balance') && !(d.property === 'column-width' && v === 'auto')) this.bump(d.property);
            break;
          // Shared borders are resolved when the table is read (table.ts).
          case 'border-collapse': if (v === 'separate' || v === 'collapse') c.collapse = v === 'collapse'; else this.bump(`border-collapse: ${v}`); break;
          case 'border-top-width': case 'border-right-width': case 'border-bottom-width': case 'border-left-width': case 'column-rule-width':
          case 'border-top-style': case 'border-right-style': case 'border-bottom-style': case 'border-left-style': case 'column-rule-style':
          case 'border-top-color': case 'border-right-color': case 'border-bottom-color': case 'border-left-color': case 'column-rule-color': {
            const [, side, part] = d.property.split('-');
            const k = side === 'rule' ? 'columnRule' : `border${side[0].toUpperCase()}${side.slice(1)}` as 'borderTop';
            const b = { ...c[k] };
            if (part === 'width') {
              const w = v === 'thin' ? 1 : v === 'medium' ? 3 : v === 'thick' ? 5 : len(v);
              if (w === null || w < 0) { this.bump(`${d.property}: ${v}`); break; }
              b.width = w;
            } else if (part === 'style') {
              if (!/^(none|hidden|dotted|dashed|solid|double|groove|ridge|inset|outset)$/.test(v)) { this.bump(`${d.property}: ${v}`); break; }
              // Styles the format does not have keep their width, drawn solid, and are reported.
              if (!BORDER_STYLES.has(v)) this.bump(`${side === 'rule' ? 'column-rule' : 'border'}-style: ${v}`);
              b.style = v;
            } else b.color = v;
            c[k] = b;
            break;
          }
          default: if (!LATER.has(d.property) && !d.property.startsWith('--')) this.bump(`property ${d.property}`);
        }
      }
    }
    if (makes) c.grid = { ...c, grid: null };
    return c;
  }
}

/** `40%` or `calc(40% - 3px)`: a margin that leans on the width of its place. */
export function shared(v: string, len: (v: string) => number | null): { pct: number; px: number } | null {
  const m = /^(-?[\d.]+)%$/.exec(v) ?? /^calc\(\s*(-?[\d.]+)%\s*([+-])\s*(\S+)\s*\)$/.exec(v);
  if (!m) return null;
  const px = m[2] ? len(m[3]) : 0;
  return px === null ? null : { pct: +m[1], px: m[2] === '-' ? -px : px };
}
const insets = (v: string) => { const p = /^inset\(\s*((?:[^()]|\([^()]*\))+?)\s*\)$/.exec(v)?.[1].split(/\s+(?![^(]*\))/); if (!p || p.length > 4) return null; const [t, r = t, b = t, l = r] = p; return [t, r, b, l]; };
export type Shape = readonly (readonly [Share, Share])[];
/** `polygon(50% 0, 100% 100%, …) content-box`: corners; null for what is not one. */
export function polygon(v: string, len: (v: string) => number | null): Shape | null {
  const m = /^polygon\((.+)\)\s+content-box$/.exec(v.trim());
  if (!m) return null;
  const out = m[1].split(/,(?![^(]*\))/).map((p) => p.trim().split(/\s+(?![^(]*\))/).map((x): Share | null => shared(x, len) ?? len(x)));
  return out.length > 2 && out.every((p) => p.length === 2 && p.every((x) => x !== null)) ? out as unknown as Shape : null;
}
/** `inset(<top> <right> 0 <left>)`: a length, and lengths or shares at the sides. */
export function insetTop(v: string, len: (v: string) => number | null): { top: number; sides?: Sides2 } | null {
  const p = insets(v), top = p && len(p[0]), right = p && (shared(p[1], len) ?? len(p[1])), left = p && (shared(p[3], len) ?? len(p[3]));
  return p && top !== null && right !== null && left !== null && len(p[2]) === 0 ? { top, ...(left || right ? { sides: { left, right } } : {}) } : null;
}
export function viewBox(v: string, len: (v: string) => number | null): ({ pct: number } | number)[] | undefined {
  const p = insets(v)?.map((x) => (/^-?[\d.]+%$/.test(x) ? { pct: parseFloat(x) } : len(x)));
  return p && p.every((x) => x !== null) ? p as number[] : undefined;
}
/** `page 3cm`, `margin center`, `-4pt`: what a place is measured from, and where in it. */
export function placeAt(v: string, x: boolean, len: (v: string) => number | null): Place['x'] | Place['y'] | null {
  const parts = v.trim().split(/\s+/), own = x ? 'column' : 'paragraph', from = parts.length === 2 ? parts[0] : own, at = parts.at(-1)!;
  if (parts.length > 2 || ![own, 'margin', 'page'].includes(from)) return null;
  const word = (x ? /^(left|center|right)$/ : /^(top|center|bottom)$/).test(at), l = word ? 0 : len(at);
  return l === null ? null : ({ from, at: word ? at : l } as Place['x']);
}
/** The same as text. */
export const placeCss = (p: Place): string[] => {
  const said = (q: Place['x'] | Place['y']) => `${/^(column|paragraph)$/.test(q.from) ? '' : `${q.from} `}${typeof q.at === 'number' ? (q.at ? `${+q.at.toFixed(2)}px` : '0') : q.at}`;
  return ['position: absolute', `--pagehtml-place-x: ${said(p.x)}`, `--pagehtml-place-y: ${said(p.y)}`, `z-index: ${p.z || 'auto'}`];
};
/** Degrees. */
export function angle(v: string): number | null { const m = /^(-?[\d.]+)(deg|turn)$/.exec(v); return m ? +m[1] * (m[2] === 'turn' ? 360 : 1) : /^[+-]?0$/.test(v) ? 0 : null; }
const shareIn = (v: string): number | null => { const m = /^(\d*\.?\d+)(%?)$/.exec(v.trim()); return m ? +m[1] / (m[2] ? 100 : 1) : null; };
export const isOpacity = (v: string) => shareIn(v) !== null;
/** `grayscale(1) brightness(1.2)`, each once and in this order; undefined for another filter. */
export function toneOf(v: string): Tone | undefined {
  const m = /^(?:grayscale\(\s*([^()]*?)\s*\))?\s*(?:brightness\(\s*([^()]*?)\s*\))?$/.exec(v.trim()), grey = m?.[1] === undefined ? 0 : m[1] === '' ? 1 : shareIn(m[1]), light = m?.[2] === undefined ? 1 : m[2] === '' ? 1 : shareIn(m[2]);
  return m && v.trim() && grey !== null && light !== null ? { grey: Math.min(1, grey), light } : undefined;
}
/** `scale` of 1 and -1 only: a mirror. */
export function mirrored(v: string): [number, number] | null { const p = v.split(/\s+/).map(Number); return p.length <= 2 && p.every((n) => Math.abs(n) === 1) ? [p[0], p[1] ?? p[0]] : null; }

const camel = (p: string) => p.replace(/-([a-z])/g, (_, ch: string) => ch.toUpperCase());

/** Line height in px for a computed style. */
export const lineHeightPx = (c: Computed) => ('factor' in c.lineHeight ? c.lineHeight.factor * c.fontSize : c.lineHeight.px);
