// How text and paragraphs of the format look in Word's terms:
// each look as a set of properties, so that a paragraph says only what its style does not,
// and a run only what its paragraph's style and its own character style do not. The way back
// of text.ts, with its measures: what the importer reads of these is what they were made from.
import { colorName, fontName, plainColor, realFonts, themeOf } from '../../document/src/theme';
import { colorParts } from '../../document/src/color';
import { linesOf, type LetterLook, type TextLine } from '../../document/src/letters';
import { madeOf, singleLine } from '../../document/src/like';
import { parseStylesheet } from '../../document/src/css';
import { stylesheetOf } from '../../document/src/reform';
import { wrapKey, type Block, type Doc, type InlineStyle, type TabStop, type Wrap } from '../../document/src/model';
import { elementOf } from '../../document/src/serialize';
import { type Computed } from '../../document/src/style';
import { type HtmlNode } from '../../document/src/html';
import { isThemeFont } from './theme';
import { effectProps, NO_EFFECTS } from './effects';
import { NO_TYPE, typeProps } from './typography';

/** Properties of a run or a paragraph: the element's name → the element. */
export type Props = Record<string, string>;

export const esc = (s: string) => s.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufdd0-\ufdef\ufffe\uffff]|[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
/** px → twentieths of a point. */
export const tw = (px: number) => Math.round(px * 15);
const el = (name: string, value?: string | number) => `<w:${name}${value === undefined ? '' : ` w:val="${value}"`}/>`;

// The order Word's schema asks for (CT_RPr, CT_PPr).
const R_ORDER = ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'vanish', 'color', 'spacing', 'w', 'kern', 'position', 'sz', 'szCs', 'u', 'bdr', 'shd', 'vertAlign', 'rtl', 'em', 'lang', 'glow', 'shadow', 'textOutline', 'textFill', 'ligatures', 'numForm', 'numSpacing', 'stylisticSets', 'rPrChange'];
const P_ORDER = ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl', 'numPr', 'pBdr', 'shd', 'tabs', 'suppressLineNumbers', 'suppressAutoHyphens', 'kinsoku', 'wordWrap', 'overflowPunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'snapToGrid', 'spacing', 'ind', 'mirrorIndents', 'jc', 'outlineLvl', 'rPr', 'sectPr', 'pPrChange'];
const inOrder = (order: string[], p: Props) => order.map((k) => p[k] ?? '').join('');
export const rPr = (p: Props) => { const x = inOrder(R_ORDER, p); return x && `<w:rPr>${x}</w:rPr>`; };
export const pPr = (p: Props) => { const x = inOrder(P_ORDER, p); return x && `<w:pPr>${x}</w:pPr>`; };

/** What is said when nothing is: Word's own defaults. */
const PLAIN: Props = {
  b: el('b', 0), bCs: el('bCs', 0), i: el('i', 0), iCs: el('iCs', 0), strike: el('strike', 0), dstrike: el('dstrike', 0), caps: el('caps', 0), smallCaps: el('smallCaps', 0), w: el('w', 100), position: el('position', 0), bdr: '<w:bdr w:val="nil"/>', color: el('color', 'auto'), spacing: el('spacing', 0), kern: el('kern', 0),
  u: el('u', 'none'), shd: '<w:shd w:val="clear" w:color="auto" w:fill="auto"/>', vertAlign: el('vertAlign', 'baseline'),
  ...NO_EFFECTS, ...NO_TYPE,
  keepNext: el('keepNext', 0), keepLines: el('keepLines', 0), pageBreakBefore: el('pageBreakBefore', 0), widowControl: el('widowControl'), suppressAutoHyphens: el('suppressAutoHyphens', 0), suppressLineNumbers: el('suppressLineNumbers', 0), snapToGrid: el('snapToGrid'), kinsoku: el('kinsoku'), wordWrap: el('wordWrap'), overflowPunct: el('overflowPunct'), autoSpaceDE: el('autoSpaceDE'), autoSpaceDN: el('autoSpaceDN'), mirrorIndents: el('mirrorIndents', 0), bidi: el('bidi', 0), ind: '<w:ind w:left="0" w:right="0" w:firstLine="0"/>', jc: el('jc', 'left'),
  tabs: '',
  pBdr: `<w:pBdr>${['top', 'left', 'bottom', 'right'].map((s) => `<w:${s} w:val="nil"/>`).join('')}</w:pBdr>`,
};
/** What `p` says that `base` does not. */
export const over = (p: Props, base: Props): Props => Object.fromEntries(Object.entries(p).filter(([k, v]) => (base[k] ?? PLAIN[k]) !== v).map(([k, v]) => [k, k === 'tabs' ? tabsOver(v, base.tabs ?? '') : v]));
/** The stops of a paragraph over those of its style, which stay unless they are taken off. */
function tabsOver(own: string, base: string): string {
  const all = (x: string) => [...x.matchAll(/<w:tab [^>]*w:pos="(-?\d+)"[^>]*>/g)], had = new Set(all(base).map((m) => m[0])), now = new Set(all(own).map((m) => m[1]));
  const said = [...all(base).filter((m) => !now.has(m[1])).map((m): [number, string] => [+m[1], `<w:tab w:val="clear" w:pos="${m[1]}"/>`]), ...all(own).filter((m) => !had.has(m[0])).map((m): [number, string] => [+m[1], m[0]])];
  return `<w:tabs>${said.sort((a, b) => a[0] - b[0]).map(([, x]) => x).join('')}</w:tabs>`;
}

// ---- Color ------------------------------------------------------------------------------

/** RRGGBB, or undefined for no color. Word has no transparency: a color lets the paper through as it would look. */
export function colorOf(css: string | undefined): string | undefined {
  // A color of the theme goes with its name, which `withTheme` says in Word's words.
  const hex = digitsOf(css), name = colorName(css);
  return hex && name ? `${hex}~${name}` : hex;
}
function digitsOf(css: string | undefined): string | undefined {
  const c = colorParts(plainColor((css ?? '').trim().toLowerCase()));
  if (!c || c.a <= 0) return undefined;
  return [c.r, c.g, c.b].map((x) => Math.round(255 - (255 - x * 255) * c.a).toString(16).padStart(2, '0')).join('').toUpperCase();
}

// ---- Fonts ------------------------------------------------------------------------------

const GENERIC: Record<string, string> = { serif: 'Times New Roman', 'sans-serif': 'Arial', monospace: 'Courier New', 'system-ui': 'Arial', cursive: 'Times New Roman', fantasy: 'Times New Roman' };
/** What Word takes for a free family a computer does not have (fontTable.xml, w:altName). */
export const INSTEAD: Record<string, string> = {
  'David Libre': 'David', Cousine: 'Courier New', Carlito: 'Calibri', Caladea: 'Cambria', Gelasio: 'Georgia', 'Miriam Libre': 'Miriam', 'Frank Ruhl Libre': 'FrankRuehl', Tinos: 'Times New Roman', Arimo: 'Arial', 'Noto Serif Hebrew': 'David', 'Noto Rashi Hebrew': 'Guttman Rashi',
  Amiri: 'Traditional Arabic', 'Noto Serif': 'Times New Roman', 'Noto Serif Devanagari': 'Mangal', 'Noto Serif Thai': 'Angsana New',
};

/** The elements around a block's own that have a class. */
function outer(b: Block | undefined): Wrap[] {
  const out: Wrap[] = [];
  type Node = HtmlNode & { parentNode?: Node | null };
  for (let n = b?.source?.node as Node | null | undefined; n?.tagName && n.tagName !== 'body'; n = n.parentNode) { const c = n.attrs?.find((a) => a.name === 'class'); if (c) out.unshift({ tag: n.tagName, attrs: [{ name: 'class', value: c.value }] }); }
  return out;
}
/** The name of a run's or a paragraph's font in Word: the one the file keeps beside the chain (--pagehtml-source-font), or the first of the chain. */
export function fontNames(doc: Doc) {
  const named = new Map<string, { chain?: string; word?: string }>();
  const plain = (v: string) => v.replace(/["']/g, '').replace(/\s*,\s*/g, ',').trim();
  const of = (get: (p: string) => string | undefined) => { const f = get('font-family'), w = get('--pagehtml-source-font'); return f === undefined && !w ? undefined : { ...(f === undefined ? {} : { chain: plain(f) }), ...(f !== undefined || w ? { word: w && plain(w) } : {}) }; };
  for (const css of stylesheetOf(doc)) for (const r of parseStylesheet(css).rules) {
    const found = of((p) => r.declarations.filter((d) => d.property === p).pop()?.value);
    if (found) for (const s of r.selectors) { const c = s.parts.length === 1 ? s.parts[0].compound : undefined; if (c?.classes.length === 1) named.set(c.classes[0], found.chain === undefined ? { ...named.get(c.classes[0]), ...found } : found); }
  }
  const said = (w: Wrap) => {
    const style = w.attrs.find((a) => a.name === 'style')?.value;
    const own = style === undefined ? undefined : of((p) => new RegExp(`(?:^|;)\\s*${p}\\s*:([^;]*)`).exec(style)?.[1]);
    return own ? [own] : (w.attrs.find((a) => a.name === 'class')?.value ?? '').split(/\s+/).reverse().flatMap((c) => named.get(c) ?? []);
  };
  const known = new Map<string, string>();
  const theme = themeOf(stylesheetOf(doc));
  return (chain: string[], wraps: readonly Wrap[], b?: Block): string => {
    const place = fontName(chain);
    if (isThemeFont(place)) return `${theme.fonts.get(`${place}-source`)?.[0] ?? madeOf(chain[0])?.word ?? chain[0]}~${place}`;
    chain = realFonts(chain);
    const around = b && elementOf(b), key = `${chain}|${wrapKey(wraps)}|${wrapKey([...outer(b), ...(around ? [around] : [])])}`, has = known.get(key);
    if (has) return has;
    const all = [...outer(b), ...(around ? [around] : []), ...wraps].reverse().flatMap(said), at = all.findIndex((x) => x.chain === chain.join(','));
    // A rule may only add a family for letters its own font lacks: the name is then on what it is laid on.
    // And it may only name another font of Word's, where the same chain stands for both: the chain is then what it is laid on.
    const alone = all.slice(0, Math.max(at, 0)).find((x) => x.chain === undefined);
    const name = (at < 0 ? undefined : alone ?? all.slice(at).find((x) => x.word && (x.chain ?? chain[0]).split(',')[0] === chain[0]))?.word || GENERIC[chain[0]] || madeOf(chain[0] ?? '')?.word || chain[0] || 'Times New Roman';
    known.set(key, name);
    return name;
  };
}

// ---- Runs -------------------------------------------------------------------------------

type TextLook = LetterLook & Pick<InlineStyle, 'fontSize' | 'fontWeight' | 'fontStyle' | 'textDecoration' | 'color'> & { fontKerning?: 'auto' | 'none'; letterSpacing?: number; backgroundColor?: string };

/** Word's name of an underline: a thick one is a kind of its own. */
function underKind({ style = 'solid', thick, words }: TextLine): string {
  const heavy = !!thick && thick >= 0.08;
  if (style === 'solid') return words ? 'words' : heavy ? 'thick' : 'single';
  return { double: 'double', dotted: heavy ? 'dottedHeavy' : 'dotted', dashed: heavy ? 'dashedHeavy' : 'dash', wavy: heavy ? 'wavyHeavy' : 'wave' }[style];
}

/** A font's name, without its place in the theme. */
export const plainFont = (f: string) => f.replace(/~--[\w-]+$/, '');

/** Everything a run looks like, but its script and its raising. Word keeps a size, bold and italic apart for complex scripts: both say the same. */
export function runProps(s: TextLook, font: string): Props {
  const size = Math.max(2, Math.round((s.fontSize / 96) * 144)), f = esc(font), bold = s.fontWeight >= 600, italic = s.fontStyle === 'italic';
  const color = colorOf(s.color), shade = colorOf(s.backgroundColor);
  const lines = linesOf(s.textDecoration), under = lines.find((l) => l.line === 'underline'), struck = lines.find((l) => l.line === 'line-through');
  const frame = s.outline?.match(/^([\d.]+)px (\w+) (.+)$/);
  const on = (name: string, yes: boolean) => (yes ? el(name) : el(name, 0));
  return {
    rFonts: `<w:rFonts w:ascii="${f}" w:hAnsi="${f}" w:eastAsia="${f}" w:cs="${f}"/>`,
    b: on('b', bold), bCs: on('bCs', bold), i: on('i', italic), iCs: on('iCs', italic), strike: on('strike', !!struck && struck.style !== 'double'), dstrike: on('dstrike', struck?.style === 'double'),
    caps: on('caps', s.caps === 'upper'), smallCaps: on('smallCaps', s.caps === 'small'), w: el('w', Math.min(600, Math.max(1, Math.round((s.stretch ?? 1) * 100)))), position: el('position', Math.round((s.rise ?? 0) * 1.5)),
    ...effectProps(s, colorOf), ...typeProps(s),
    bdr: frame ? line('bdr', +frame[1], frame[3], 0, frame[2]) : PLAIN.bdr,
    color: el('color', !color || color === '000000' ? 'auto' : color), spacing: el('spacing', tw(s.letterSpacing ?? 0)), kern: el('kern', s.fontKerning === 'none' ? 0 : 2),
    sz: el('sz', size), szCs: el('szCs', size), u: under ? `<w:u w:val="${underKind(under)}"${under.color && colorOf(under.color) ? ` w:color="${colorOf(under.color)}"` : ''}/>` : PLAIN.u,
    shd: `<w:shd w:val="clear" w:color="auto" w:fill="${shade ?? 'auto'}"/>`,
  };
}

/** Which properties a declaration of a character style is. */
export const OF_CSS: Record<string, string[]> = {
  'font-family': ['rFonts'], 'font-size': ['sz', 'szCs'], 'font-weight': ['b', 'bCs'], 'font-style': ['i', 'iCs'], 'text-decoration': ['u', 'strike', 'dstrike'], 'text-decoration-line': ['u', 'strike', 'dstrike'], 'text-decoration-style': ['u', 'strike', 'dstrike'], 'text-decoration-color': ['u'], 'text-decoration-thickness': ['u'], 'text-decoration-skip-spaces': ['u'],
  'text-transform': ['caps', 'smallCaps'], 'font-variant-caps': ['caps', 'smallCaps'], 'font-variant': ['caps', 'smallCaps', 'ligatures', 'numForm', 'numSpacing'], '--pagehtml-letter-width': ['w'], 'vertical-align': ['position'], outline: ['bdr'], color: ['color', 'textFill'], 'text-shadow': ['shadow', 'glow'], '-webkit-text-stroke': ['textOutline'],
  'font-variant-ligatures': ['ligatures'], 'font-variant-numeric': ['numForm', 'numSpacing'], 'font-feature-settings': ['stylisticSets'], 'text-emphasis-style': ['em'], 'text-emphasis-position': ['em'],
  'background-color': ['shd'], 'letter-spacing': ['spacing'], 'font-kerning': ['kern'],
};
const TOGGLES = new Set(['b', 'bCs', 'i', 'iCs', 'strike', 'dstrike', 'caps', 'smallCaps']);
/** A character style laid on a paragraph's: bold in both is not bold (ECMA-376, §17.7.3). */
export function laid(base: Props, style: Props): Props {
  const out = { ...base };
  for (const [k, v] of Object.entries(style)) out[k] = !TOGGLES.has(k) ? v : el(k) === v ? (base[k] === v ? el(k, 0) : v) : base[k] ?? el(k, 0);
  return out;
}

const RTL = /[\u0590-\u08ff\ufb1d-\ufdff\ufe70-\ufefc]|\ud802|\ud803|\ud83a|\ud83b/, LTR = /[\p{L}]/u;
/** The text in stretches of one direction, as the bidi algorithm reads it: what stands between two of one direction goes with them, the rest with the paragraph. */
export function byDirection(text: string, rtl: boolean): { start: number; end: number; rtl: boolean }[] {
  const out: { start: number; end: number; rtl: boolean }[] = [];
  let from = 0, last = rtl;
  const put = (end: number, dir: boolean) => { if (end <= from) return; const p = out[out.length - 1]; if (p?.rtl === dir) p.end = end; else out.push({ start: from, end, rtl: dir }); from = end; };
  let neutral = 0;
  for (const m of text.matchAll(/[\p{L}\p{M}]+/gu)) {
    const dir = RTL.test(m[0]) ? true : LTR.test(m[0]) ? false : last;
    if (m.index > neutral) put(m.index, dir === last ? dir : digits(text.slice(neutral, m.index), last) ? last : rtl);
    put(m.index + m[0].length, dir);
    neutral = m.index + m[0].length;
    last = dir;
  }
  put(text.length, last === rtl ? rtl : digits(text.slice(neutral), last) ? last : rtl);
  return out;
}
/** Digits right after a word go with it: "chapter 3". */
const digits = (t: string, last: boolean) => !last && /^\s*\d[\d.,:]*$/.test(t.trim());

// ---- Paragraphs -------------------------------------------------------------------------

export interface At {
  /** From the edges of what holds the paragraph to its text, at the side lines start and at the other (px). */
  start: number; end: number;
  before: number; after: number;
  /** A picture in it, which an exact line would cut. */
  tall?: boolean;
  /** Chinese or Japanese over a grid: its single line is its letters'. */
  east?: boolean;
  /** The document has Chinese or Japanese in it: Word's rules for it are said. */
  han?: boolean;
  /** Its font in Word, whose own height is Word's single line. */
  font: string;
}

export const indent = (at: Pick<At, 'start' | 'end'>, first: number) =>
  `<w:ind w:left="${tw(at.start)}" w:right="${tw(at.end)}" w:${first < 0 ? 'hanging' : 'firstLine'}="${Math.abs(tw(first))}"/>`;

const STOP: Record<TabStop['align'], string> = { start: 'left', center: 'center', end: 'right', decimal: 'decimal' }, LEAD = { dotted: 'dot', dashed: 'hyphen', solid: 'underscore' };
const tabsXml = (stops: readonly TabStop[]) => (stops.length ? `<w:tabs>${stops.map((s) => `<w:tab w:val="${STOP[s.align]}"${s.leader ? ` w:leader="${LEAD[s.leader]}"` : ''} w:pos="${tw(s.at)}"/>`).join('')}</w:tabs>` : '');

const LINES: Record<string, string> = { dashed: 'dashed', dotted: 'dotted', double: 'double' };
/** A border: its width in eighths of a point, of a double one that of each of its lines, and its room from the text in points. */
export const line = (side: string, width: number, color: string, space = 0, style = 'solid') =>
  `<w:${side} w:val="${LINES[style] ?? 'single'}" w:sz="${Math.min(96, Math.max(2, Math.round(width * (style === 'double' ? 2 : 6))))}" w:space="${Math.min(31, Math.round(space * 0.75))}" w:color="${colorOf(color) ?? 'auto'}"/>`;

export function paraProps(c: Computed, at: At): Props {
  const rtl = c.direction === 'rtl', shade = colorOf(c.backgroundColor);
  const height = c.lineMin ? { line: tw(c.lineMin), rule: 'atLeast' } : 'factor' in c.lineHeight ? { line: Math.round((c.lineHeight.factor / (at.east ? 1 : singleLine(plainFont(at.font)))) * 240), rule: 'auto' } : { line: tw(c.lineHeight.px), rule: at.tall ? 'atLeast' : 'exact' };
  const align = c.textAlign === 'left' || c.textAlign === 'right' ? ((c.textAlign === 'right') === rtl ? 'start' : 'end') : c.textAlign;
  const borders = ([['top', c.borderTop, c.paddingTop], ['left', c.borderLeft, c.paddingLeft], ['bottom', c.borderBottom, c.paddingBottom], ['right', c.borderRight, c.paddingRight]] as const)
    .map(([side, b, pad]) => (b.style === 'none' || b.style === 'hidden' || b.width <= 0 ? '' : line(side, b.width, b.color === 'currentcolor' ? c.color : b.color, pad, b.style))).join('');
  return {
    keepNext: /^avoid/.test(c.breakAfter) ? el('keepNext') : PLAIN.keepNext, keepLines: /^avoid/.test(c.breakInside) ? el('keepLines') : PLAIN.keepLines,
    suppressAutoHyphens: c.hyphens === 'auto' ? PLAIN.suppressAutoHyphens : el('suppressAutoHyphens'),
    widowControl: c.orphans > 1 || c.widows > 1 ? PLAIN.widowControl : el('widowControl', 0),
    pBdr: borders ? `<w:pBdr>${borders}</w:pBdr>` : PLAIN.pBdr, shd: `<w:shd w:val="clear" w:color="auto" w:fill="${shade ?? 'auto'}"/>`,
    tabs: tabsXml(c.tabStops),
    wordWrap: c.breakAll || c.breakAnywhere ? el('wordWrap', 0) : PLAIN.wordWrap,
    ...(at.han ? { kinsoku: c.breakAnywhere ? el('kinsoku', 0) : PLAIN.kinsoku, overflowPunct: c.hangEnd ? PLAIN.overflowPunct : el('overflowPunct', 0), autoSpaceDE: c.autospace === 'both' || c.autospace === 'alpha' ? PLAIN.autoSpaceDE : el('autoSpaceDE', 0), autoSpaceDN: c.autospace === 'both' || c.autospace === 'digits' ? PLAIN.autoSpaceDN : el('autoSpaceDN', 0) } : {}),
    bidi: rtl ? el('bidi') : PLAIN.bidi,
    spacing: `<w:spacing w:before="${Math.max(0, tw(at.before))}" w:after="${Math.max(0, tw(at.after))}" w:line="${Math.max(1, height.line)}" w:lineRule="${height.rule}"/>`,
    ind: indent(at, c.textIndent),
    snapToGrid: c.lineStep || height.rule === 'exact' ? PLAIN.snapToGrid : el('snapToGrid', 0), suppressLineNumbers: c.uncounted ? el('suppressLineNumbers') : PLAIN.suppressLineNumbers, mirrorIndents: c.mirror ? el('mirrorIndents') : PLAIN.mirrorIndents,
    jc: el('jc', align === 'justify' ? (c.textJustify === 'inter-character' ? (c.alignLast === 'justify' ? 'distribute' : 'thaiDistribute') : c.kashida !== 'none' ? `${c.kashida}Kashida` : 'both') : align === 'center' ? 'center' : align === 'end' ? 'right' : 'left'),
  };
}
