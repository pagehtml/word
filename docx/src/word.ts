// What Word says about a paragraph or a run, read from its XML: styles and what they are
// based on, list numbering, footnote numbering, fonts and sizes. mammoth reads none of
// this; convert.ts carries what a book needs of it into the HTML.

/** An expression made of a name, made once: a file asks for each of a few dozen of them tens of thousands of times. */
const made = (of: (name: string) => string) => { const known = new Map<string, RegExp>(); return (name: string) => known.get(name) ?? known.set(name, new RegExp(of(name))).get(name)!; };
const ATTR = made((name) => `${name}="([^"]*)"`), ON_OFF = made((tag) => `<w:${tag}(?: w:val="([^"]*)")?\\s*/>`), SIDE = made((side) => `<w:${side} [^>]*>`);
const attr = (tag: string, name: string) => tag.match(ATTR(name))?.[1];
export const onOff = (xml: string, tag: string): boolean | undefined => {
  const m = xml.match(ON_OFF(tag));
  return m ? !['0', 'false', 'off'].includes(m[1] ?? '') : undefined;
};
export const num = (v: string | undefined) => (v === undefined || v === '' ? undefined : Number(v));

import { readType } from './typography';
import type { BorderArt } from '../../document/src/borderart';
import { decode } from './inspect';
import { readEffects } from './effects';

export interface RunProps {
  font?: string;
  csFont?: string;
  /** Chinese, Japanese and Korean have a font and a language of their own. */
  eaFont?: string;
  size?: number;
  csSize?: number;
  bold?: boolean;
  csBold?: boolean;
  italic?: boolean;
  csItalic?: boolean;
  vanish?: boolean;
  /** RRGGBB, or auto. */
  color?: string;
  highlight?: string;
  /** The run's shading: RRGGBB, or auto. */
  shade?: string;
  underline?: string;
  /** The underline's own color: RRGGBB, or auto. */
  underColor?: string;
  strike?: boolean;
  dstrike?: boolean;
  raise?: string;
  /** Space after each letter, twentieths of a point. */
  spacing?: number;
  /** The least size that is kerned, half-points; 0 is none. */
  kern?: number;
  lang?: string;
  csLang?: string;
  eaLang?: string;
  caps?: boolean;
  smallCaps?: boolean;
  /** Raised or lowered by half-points, and drawn at a share of its width. */
  position?: number;
  scale?: number;
  /** The frame around the run. */
  frame?: BorderLine;
  /** Its shadow, glow, outline and fill (effects.ts), each as the file has it. */
  shadow?: string; glow?: string; edge?: string; ink?: string; old?: string;
  /** What it asks of its font, and its emphasis mark (typography.ts), each as the file has it. */
  ligatures?: string; numForm?: string; numSpacing?: string; sets?: string; em?: string;
}

/** One line of a paragraph's border: its style's name, width in eighths of a point, and space from the text in points. */
export interface BorderLine { style: string; size: number; space: number; color?: string }

export interface ParaProps {
  bidi?: boolean;
  jc?: string;
  outline?: number;
  indStart?: number;
  indEnd?: number;
  /** The first line's indent; below 0, a hanging one. */
  indFirst?: number;
  before?: number;
  after?: number;
  autoBefore?: boolean;
  autoAfter?: boolean;
  line?: number;
  lineRule?: string;
  contextual?: boolean;
  keepNext?: boolean;
  keepLines?: boolean;
  widowControl?: boolean;
  /** `suppressAutoHyphens`. */
  noHyphens?: boolean;
  /** `snapToGrid`: off, its lines keep their own height where the section has a grid of lines. */
  snap?: boolean;
  /** Of Chinese and Japanese: rules of where a line starts and ends, Latin words kept whole, stops that hang, and room beside letters and digits. Each is on in Word when nothing is said. */
  kinsoku?: boolean; wholeWords?: boolean; hangs?: boolean; roomLatin?: boolean; roomDigits?: boolean;
  /** The file has text these are for. */
  han?: boolean;
  /** `suppressLineNumbers`, `mirrorIndents`. */
  uncounted?: boolean;
  mirror?: boolean;
  /** Our own mark: its last line is in the middle (last.ts). */
  lastCenter?: boolean;
  /** The grid of lines it stands on, twentieths of a point: of its section, 0 in a cell; missing in a file with none. */
  grid?: number;
  /** Its text is Chinese or Japanese: the height that is fit to the grid is that of such a font, its size. */
  east?: boolean;
  pageBreakBefore?: boolean;
  shade?: string;
  border?: { top?: BorderLine; right?: BorderLine; bottom?: BorderLine; left?: BorderLine };
  tabs?: boolean;
  /** Its tab stops as the layer writes them, and those it takes off (`clear`). */
  tabList?: WordTab[];
  /** Its tab stops in order, by what they do: center, right, left. */
  stops?: string[];
  numId?: string;
  ilvl?: number;
}

export interface WordTab { pos: number; val: string; leader?: string }
/** The stops of a paragraph, those of the layers below it folded in: one at the same place stands for it, or takes it off. */
export const tabStops = (list: WordTab[] | undefined) => (list ?? []).filter((t) => /^(?:left|start|num|center|right|end|decimal)$/.test(t.val)).sort((a, b) => a.pos - b.pos);

/** A property's shading: the fill, or the pattern's color when that covers it. */
const shading = (xml: string) => {
  const t = xml.match(/<w:shd [^>]*>/)?.[0];
  return t && (attr(t, 'w:val') === 'solid' ? attr(t, 'w:color') : attr(t, 'w:fill'));
};


export function readRunProps(rpr: string): RunProps {
  const fonts = rpr.match(/<w:rFonts [^>]*>/)?.[0] ?? '';
  return {
    // A place in the theme wins over a name beside it (ECMA-376, §17.3.2.26).
    font: themed(attr(fonts, 'w:asciiTheme') ?? attr(fonts, 'w:hAnsiTheme')) ?? attr(fonts, 'w:ascii') ?? attr(fonts, 'w:hAnsi'),
    csFont: themed(attr(fonts, 'w:cstheme')) ?? attr(fonts, 'w:cs'),
    eaFont: themed(attr(fonts, 'w:eastAsiaTheme')) ?? attr(fonts, 'w:eastAsia'),
    size: num(rpr.match(/<w:sz w:val="(\d+)"/)?.[1]),
    csSize: num(rpr.match(/<w:szCs w:val="(\d+)"/)?.[1]),
    bold: onOff(rpr, 'b'),
    csBold: onOff(rpr, 'bCs'),
    italic: onOff(rpr, 'i'),
    csItalic: onOff(rpr, 'iCs'),
    vanish: onOff(rpr, 'vanish'),
    color: rpr.match(/<w:color [^>]*w:val="(\w+)"/)?.[1],
    highlight: rpr.match(/<w:highlight w:val="(\w+)"/)?.[1],
    shade: shading(rpr),
    underline: rpr.match(/<w:u [^>]*w:val="(\w+)"/)?.[1],
    underColor: attr(rpr.match(/<w:u [^>]*>/)?.[0] ?? '', 'w:color'),
    strike: onOff(rpr, 'strike'),
    dstrike: onOff(rpr, 'dstrike'),
    raise: rpr.match(/<w:vertAlign w:val="(\w+)"/)?.[1],
    spacing: num(rpr.match(/<w:spacing [^>]*w:val="(-?\d+)"/)?.[1]),
    kern: num(rpr.match(/<w:kern w:val="(\d+)"/)?.[1]),
    lang: attr(rpr.match(/<w:lang [^>]*>/)?.[0] ?? '', 'w:val'),
    csLang: attr(rpr.match(/<w:lang [^>]*>/)?.[0] ?? '', 'w:bidi'),
    eaLang: attr(rpr.match(/<w:lang [^>]*>/)?.[0] ?? '', 'w:eastAsia'),
    caps: onOff(rpr, 'caps'),
    smallCaps: onOff(rpr, 'smallCaps'),
    position: num(rpr.match(/<w:position w:val="(-?\d+)"/)?.[1]),
    scale: num(rpr.match(/<w:w w:val="(\d+)%?"/)?.[1]),
    frame: borderLine(rpr, 'bdr'),
    ...readEffects(rpr), ...readType(rpr),
  };
}

const themed = (place: string | undefined) => (place ? `theme:${place}` : undefined);

/**
 * A border of Word's as CSS has it: its style, and its width in points. Word's width of a double
 * line is that of each of its two, CSS's is of all three thirds, and two lines need 3px to be two.
 * `as`: false when CSS has no such style, and the nearest one is drawn.
 */
export function cssBorder(style: string, size: number): { css: 'solid' | 'double' | 'dotted' | 'dashed'; width: number; as: boolean } {
  const css = /^(double|triple|th(in|ick)Th)/.test(style) ? 'double' : style === 'dotted' ? 'dotted' : /^(dash|dotD)/.test(style) ? 'dashed' : 'solid';
  return { css, width: css === 'double' ? Math.max(2.25, (size / 8) * 3) : size / 8, as: /^(single|thick|double|dotted|dashed|dashSmallGap)$/.test(style) };
}

/** Word's rows of small pictures around a page, as the nearest of ours: its own drawings are Microsoft's. */
const ARTS: [RegExp, BorderArt][] = [[/^th(ick)Thin(Small|Medium|Large)Gap$/, 'thick-thin'], [/^thinThick(Small|Medium|Large)Gap$/, 'thin-thick'], [/^(basic(Black|White)Dots|ovals|rings|circles|eggs|balloon|moons|hypnotic|compass|clocks)/, 'dots'], [/^(check|cross|mosaic|weaving|woodwork|quadrants)/, 'checks'], [/diamond|gems|harlequin|xIllusions/i, 'diamonds'], [/star|snowflake|sun|sky|firecracker|confetti/i, 'stars'], [/heart/i, 'hearts'], [/flower|poinsettia|holly|leaf|vine|tree|palm|apple|pumpkin|roses|teacup/i, 'flowers'], [/triangle|pyramid|teeth|sawtooth/i, 'triangles'], [/zigZag|lightning|heebie|tribal|southwest|northwest/i, 'zigzag'], [/wave|scallop|swirl|twisted|celtic/i, 'waves'], [/squares|blocks|rectangles|^[a-z]+[A-Z0-9]/, 'squares']];
export const borderArtOf = (style: string): BorderArt | undefined => (/^(dash|dot|double|wave|three|out|in|thick$|single|triple|thinThickThin)/.test(style) ? undefined : ARTS.find(([re]) => re.test(style))?.[1]);
/** Those that are drawn as Word draws them, or as near as one row of shapes is to another. */
export const sameArt = (style: string) => /^(th(ick|in)Th(ick|in)(Small|Medium|Large)Gap|basicBlack(Squares|Dots)|hearts|starsBlack|doubleDiamonds|checkered|triangles|zigZag|waveline|flowersTiny)$/.test(style);
export const WORD_ARTS: Record<BorderArt, string> = { squares: 'basicBlackSquares', checks: 'checkered', diamonds: 'doubleDiamonds', dots: 'basicBlackDots', stars: 'starsBlack', hearts: 'hearts', flowers: 'flowersTiny', triangles: 'triangles', zigzag: 'zigZag', waves: 'waveline', 'thick-thin': 'thickThinSmallGap', 'thin-thick': 'thinThickSmallGap' };

function borderLine(xml: string, side: string): BorderLine | undefined {
  const t = xml.match(SIDE(side))?.[0];
  return t ? { style: attr(t, 'w:val') ?? 'none', size: num(attr(t, 'w:sz')) ?? 4, space: num(attr(t, 'w:space')) ?? 0, color: attr(t, 'w:color') } : undefined;
}

const stops = (ppr: string) => {
  const all = [...ppr.matchAll(/<w:tab [^>]*>/g)].map((m) => ({ val: attr(m[0], 'w:val') ?? '', pos: num(attr(m[0], 'w:pos')) ?? 0 })).filter((t) => /^(center|right|end|left|start)$/.test(t.val));
  return all.length ? all.sort((a, b) => a.pos - b.pos).map((t) => (t.val === 'end' ? 'right' : t.val === 'start' ? 'left' : t.val)) : undefined;
};

const tabList = (ppr: string): WordTab[] | undefined => {
  const all = [...ppr.matchAll(/<w:tab [^>]*>/g)].map((m) => ({ pos: num(attr(m[0], 'w:pos')) ?? 0, val: attr(m[0], 'w:val') ?? 'left', leader: attr(m[0], 'w:leader') }));
  return all.length ? all : undefined;
};

export function readParaProps(xml: string): ParaProps {
  // The properties of the paragraph's mark (rPr) are its mark's.
  const ppr = xml.replace(/<w:rPr>[\s\S]*?<\/w:rPr>/g, '');
  const space = ppr.match(/<w:spacing [^>]*>/)?.[0] ?? '';
  const on = (v: string | undefined) => (v === undefined ? undefined : !['0', 'false', 'off'].includes(v));
  const box = ppr.match(/<w:pBdr>[\s\S]*?<\/w:pBdr>/)?.[0];
  const ind = ppr.match(/<w:ind [^>]*>/)?.[0] ?? '';
  const numPr = ppr.match(/<w:numPr>[\s\S]*?<\/w:numPr>/)?.[0] ?? '';
  return {
    bidi: onOff(ppr, 'bidi'),
    jc: ppr.match(/<w:jc w:val="(\w+)"/)?.[1],
    outline: num(ppr.match(/<w:outlineLvl w:val="(\d+)"/)?.[1]),
    // In a right-to-left paragraph Word's "left" is its start, as the name "start" says.
    indStart: num(attr(ind, 'w:start') ?? attr(ind, 'w:left')),
    indEnd: num(attr(ind, 'w:end') ?? attr(ind, 'w:right')),
    indFirst: attr(ind, 'w:hanging') !== undefined ? -num(attr(ind, 'w:hanging'))! || 0 : num(attr(ind, 'w:firstLine')),
    before: num(attr(space, 'w:before')),
    after: num(attr(space, 'w:after')),
    autoBefore: on(attr(space, 'w:beforeAutospacing')),
    autoAfter: on(attr(space, 'w:afterAutospacing')),
    line: num(attr(space, 'w:line')),
    // A line without a rule is a share of the single line, whatever a style below said.
    lineRule: attr(space, 'w:lineRule') ?? (attr(space, 'w:line') !== undefined ? 'auto' : undefined),
    contextual: onOff(ppr, 'contextualSpacing'),
    keepNext: onOff(ppr, 'keepNext'),
    keepLines: onOff(ppr, 'keepLines'),
    widowControl: onOff(ppr, 'widowControl'),
    noHyphens: onOff(ppr, 'suppressAutoHyphens'),
    snap: onOff(ppr, 'snapToGrid'),
    uncounted: onOff(ppr, 'suppressLineNumbers'),
    kinsoku: onOff(ppr, 'kinsoku'), wholeWords: onOff(ppr, 'wordWrap'), hangs: onOff(ppr, 'overflowPunct'), roomLatin: onOff(ppr, 'autoSpaceDE'), roomDigits: onOff(ppr, 'autoSpaceDN'),
    mirror: onOff(ppr, 'mirrorIndents'),
    lastCenter: ppr.includes('<w:lastLine ') || undefined,
    pageBreakBefore: onOff(ppr, 'pageBreakBefore'),
    shade: shading(ppr.replace(/<w:pBdr>[\s\S]*?<\/w:pBdr>/, '')),
    border: box ? { top: borderLine(box, 'top'), right: borderLine(box, '(?:right|end)'), bottom: borderLine(box, 'bottom'), left: borderLine(box, '(?:left|start)') } : undefined,
    tabs: /<w:tab [^>]*w:val="(?!clear)/.test(ppr) || undefined,
    stops: stops(ppr),
    tabList: tabList(ppr),
    numId: numPr.match(/<w:numId w:val="(\d+)"/)?.[1],
    ilvl: num(numPr.match(/<w:ilvl w:val="(\d+)"/)?.[1]),
  };
}

/** Later layers win; a property a layer leaves out is taken from the one below. */
export function merge<T extends object>(...layers: T[]): T {
  const out = {} as T;
  for (const l of layers) for (const [k, v] of Object.entries(l)) {
    if (v === undefined) continue;
    const under = (out as Record<string, unknown>)[k] as WordTab[] | undefined;
    (out as Record<string, unknown>)[k] = k === 'tabList' && under ? [...under.filter((t) => !(v as WordTab[]).some((u) => u.pos === t.pos)), ...(v as WordTab[])] : v;
  }
  return out;
}

interface StyleDef { type: string; name: string; basedOn?: string; para: ParaProps; run: RunProps }

export class Styles {
  private defs: Record<string, StyleDef> = {};
  private defaultPara: string | null = null;
  private docPara: ParaProps;
  private docRun: RunProps;
  private cache = new Map<string, { para: ParaProps; run: RunProps }>();

  constructor(xml: string | undefined) {
    const src = xml ?? '';
    for (const m of src.matchAll(/<w:style ([^>]*)>([\s\S]*?)<\/w:style>/g)) {
      const id = attr(m[1], 'w:styleId');
      if (!id) continue;
      const type = attr(m[1], 'w:type') ?? 'paragraph';
      if (type === 'paragraph' && /w:default="(1|true)"/.test(m[1])) this.defaultPara = id;
      this.defs[id] = {
        type,
        name: decode(m[2].match(/<w:name w:val="([^"]*)"/)?.[1] ?? id),
        basedOn: m[2].match(/<w:basedOn w:val="([^"]+)"/)?.[1],
        para: readParaProps(m[2].match(/<w:pPr>[\s\S]*?<\/w:pPr>/)?.[0] ?? ''),
        run: readRunProps(m[2].match(/<w:rPr>[\s\S]*?<\/w:rPr>/)?.[0] ?? ''),
      };
    }
    this.docPara = readParaProps(src.match(/<w:pPrDefault>[\s\S]*?<\/w:pPrDefault>/)?.[0] ?? '');
    this.docRun = readRunProps(src.match(/<w:rPrDefault>[\s\S]*?<\/w:rPrDefault>/)?.[0] ?? '');
  }

  name(id: string | undefined): string | undefined {
    return this.defs[id ?? this.defaultPara ?? '']?.name;
  }

  /** The style a paragraph that names none, or one the file does not have, is set in. */
  paraId(id: string | undefined): string {
    return id !== undefined && this.defs[id] ? id : this.defaultPara ?? '';
  }

  /** The paragraph style a field names, by its name or its id. */
  idOf(name: string): string | undefined {
    const is = (a: string) => a.toLowerCase() === name.toLowerCase();
    // A bare digit is a heading's level (STYLEREF 1).
    const heading = /^[1-9]$/.test(name) ? `heading ${name}` : undefined;
    return Object.keys(this.defs).find((k) => this.defs[k].type === 'paragraph' && (is(this.defs[k].name) || is(k) || this.defs[k].name.toLowerCase() === heading));
  }

  /** The name of the style this one is based on. */
  parent(id: string): string | undefined {
    return this.defs[this.defs[id]?.basedOn ?? '']?.name;
  }

  has(id: string | undefined): id is string { return id !== undefined && !!this.defs[id]; }

  /** A style with everything it is based on folded in (docDefaults at the bottom). */
  resolved(id: string | undefined, paragraph = true): { para: ParaProps; run: RunProps } {
    const key = `${paragraph ? 'p' : 'r'}:${id ?? ''}`;
    const hit = this.cache.get(key);
    if (hit) return hit;
    const chain: StyleDef[] = [];
    let s = this.defs[id ?? (paragraph ? this.defaultPara ?? '' : '')];
    for (let seen = 0; s && seen < 20; s = this.defs[s.basedOn ?? ''], seen++) chain.unshift(s);
    const out = {
      para: merge<ParaProps>(paragraph ? this.docPara : {}, ...chain.map((c) => c.para)),
      run: merge<RunProps>(paragraph ? this.docRun : {}, ...chain.map((c) => c.run)),
    };
    this.cache.set(key, out);
    return out;
  }

  /** The run as Word draws it: document defaults, paragraph style, character style, run. */
  run(paraStyle: string | undefined, runStyle: string | undefined, own: RunProps): RunProps {
    const para = this.resolved(paraStyle).run, char = runStyle ? this.resolved(runStyle, false).run : {};
    const out = merge<RunProps>(para, char, own);
    // Bold and its like toggle: on in the paragraph's style and in the character's, they are off (ECMA-376, §17.7.3).
    for (const k of ['bold', 'csBold', 'italic', 'csItalic', 'caps', 'smallCaps', 'strike', 'dstrike'] as const) if (own[k] === undefined && para[k] && char[k]) out[k] = false;
    return out;
  }
}

interface Level { fmt?: string; text?: string; start: number; suff: string; legal: boolean; picture: boolean; style?: string; restart?: number; para: ParaProps; run: RunProps }

/** What stands before a numbered paragraph, as Word counts it. */
export interface NumberPlace {
  /** The list it is counted in, and its level there. */
  list: string;
  level: number;
  /** Its own count. */
  count: number;
  /** The text of its level, cut where the numbers go in. None: a bullet, or a level that draws nothing. */
  parts?: (string | { level: number; value: number; fmt: string })[];
  bullet: boolean;
  /** What is between the number and the text. */
  tail: '\t' | ' ' | '';
  /** How the level draws it, over the paragraph's mark. */
  run: RunProps;
}

/**
 * Word's list numbering: each level's format and text ("פרק %1", "%1.%2."), and the
 * counters, kept in document order, that make the number Word draws on a paragraph.
 * Numbers continue across the w:num instances of one abstract list unless an instance
 * starts a level over (startOverride), as in Word.
 */
export class Numbering {
  private abstract: Record<string, Record<number, Level>> = {};
  private nums: Record<string, { abstract: string; overrides: Record<number, number>; levels: Record<number, Level> }> = {};
  private counters: Record<string, number[]> = {};
  private started = new Set<string>();
  /** Lists whose numbers start again in each section (`w15:restartNumberingAfterBreak`), and the section each was last counted in. */
  private bySection = new Set<string>();
  private section = new Map<string, number>();

  constructor(xml: string | undefined) {
    const read = (x: string): Level => ({
      fmt: x.match(/<w:numFmt w:val="([^"]+)"/)?.[1],
      text: x.match(/<w:lvlText [^>]*w:val="([^"]*)"/)?.[1],
      start: num(x.match(/<w:start w:val="(\d+)"/)?.[1]) ?? 0,
      suff: x.match(/<w:suff w:val="(\w+)"/)?.[1] ?? 'tab',
      legal: onOff(x, 'isLgl') === true,
      picture: x.includes('<w:lvlPicBulletId '),
      style: x.match(/<w:pStyle w:val="([^"]+)"/)?.[1],
      para: readParaProps(x.match(/<w:pPr>[\s\S]*?<\/w:pPr>/)?.[0] ?? ''),
      run: readRunProps(x.match(/<w:rPr>[\s\S]*?<\/w:rPr>/)?.[0] ?? ''),
      restart: num(x.match(/<w:lvlRestart w:val="(\d+)"/)?.[1]),
    });
    // A list may be written in a style of lists, and others point there (styleLink, numStyleLink).
    const linked: Record<string, string> = {}, links: Record<string, string> = {};
    for (const m of (xml ?? '').matchAll(/<w:abstractNum [^>]*w:abstractNumId="(\d+)"[^>]*>([\s\S]*?)<\/w:abstractNum>/g)) {
      const levels: Record<number, Level> = {};
      if (/ w15:restartNumberingAfterBreak="(?:1|true|on)"/.test(m[0].slice(0, m[0].indexOf('>')))) this.bySection.add(m[1]);
      for (const l of m[2].matchAll(/<w:lvl [^>]*w:ilvl="(\d+)"[^>]*>([\s\S]*?)<\/w:lvl>/g)) levels[+l[1]] = read(l[2]);
      this.abstract[m[1]] = levels;
      const own = m[2].match(/<w:styleLink w:val="([^"]+)"/)?.[1], to = m[2].match(/<w:numStyleLink w:val="([^"]+)"/)?.[1];
      if (own) linked[own] = m[1];
      if (to) links[m[1]] = to;
    }
    for (const m of (xml ?? '').matchAll(/<w:num [^>]*w:numId="(\d+)"[^>]*>([\s\S]*?)<\/w:num>/g)) {
      const a = m[2].match(/<w:abstractNumId w:val="(\d+)"/)?.[1];
      if (!a) continue;
      const overrides: Record<number, number> = {}, levels: Record<number, Level> = {};
      for (const o of m[2].matchAll(/<w:lvlOverride w:ilvl="(\d+)"[^>]*>([\s\S]*?)<\/w:lvlOverride>/g)) {
        const st = o[2].match(/<w:startOverride w:val="(\d+)"/)?.[1], lvl = o[2].match(/<w:lvl [^>]*>([\s\S]*?)<\/w:lvl>/)?.[1];
        if (st !== undefined) overrides[+o[1]] = +st;
        if (lvl !== undefined) levels[+o[1]] = read(lvl);
      }
      this.nums[m[1]] = { abstract: linked[links[a] ?? ''] ?? a, overrides, levels };
    }
  }

  /** The levels of a list as this instance of it has them. */
  private levels(numId: string): Record<number, Level> {
    const n = this.nums[numId];
    return n ? { ...this.abstract[n.abstract], ...n.levels } : {};
  }

  /** The level a paragraph is on: its own, its style's, or the level linked to its style. */
  level(numId: string, ilvl: number | undefined, style: string | undefined): number {
    if (ilvl !== undefined) return ilvl;
    const levels = this.levels(numId);
    for (const [k, l] of Object.entries(levels)) if (style && l.style === style) return +k;
    return 0;
  }

  /** The indents a level gives its paragraphs. */
  para(numId: string, ilvl: number): ParaProps {
    return this.levels(numId)[ilvl]?.para ?? {};
  }

  /** The list a paragraph is counted in. */
  list(numId: string): string | undefined { return this.nums[numId]?.abstract; }

  /** Where a level starts, and whether it starts over after one of level `after` (lvlRestart 0 means never). */
  start(numId: string, ilvl: number): number { return this.levels(numId)[ilvl]?.start ?? 1; }
  restarts(numId: string, ilvl: number, after: number): boolean {
    const r = this.levels(numId)[ilvl]?.restart;
    return ilvl > after && r !== 0 && (r === undefined || r - 1 <= after);
  }

  /** A level whose number is one an `ol` draws by itself: its own count and a full stop, hung before the text. Bullets are an `ul`'s. */
  plain(numId: string, ilvl: number): boolean {
    const l = this.levels(numId)[ilvl];
    return !l || !l.fmt || l.fmt === 'bullet' || l.fmt === 'none' || !l.text || (l.text.trim() === `%${ilvl + 1}.` && (l.fmt === 'decimal' || listStyle(l.fmt) !== undefined));
  }

  /** The bullet is a picture. Browsers draw one only in the size of its file, so it is not in the format. */
  picture(numId: string, ilvl: number): boolean { return this.levels(numId)[ilvl]?.picture ?? false; }

  /** What stands before the paragraph `next` has just counted. */
  place(numId: string, ilvl: number): NumberPlace | undefined {
    const levels = this.levels(numId), l = levels[ilvl], list = this.nums[numId]?.abstract, c = this.counters[list ?? ''];
    if (!l || !c) return undefined;
    const bullet = l.fmt === 'bullet', shown = !bullet && l.fmt && l.fmt !== 'none' && l.text;
    // Of the text itself no space stays before the tab.
    const text = decode(l.text ?? '').trim(), parts: NonNullable<NumberPlace['parts']> = [];
    if (shown) for (const t of text.split(/(%[1-9])/)) {
      const d = /^%[1-9]$/.test(t) ? +t[1] - 1 : -1;
      if (d < 0) { if (t) parts.push(t); } else if (levels[d]?.fmt !== 'none') parts.push({ level: d, value: c[d] ?? levels[d]?.start ?? 1, fmt: l.legal ? 'decimal' : levels[d]?.fmt ?? 'decimal' });
    }
    return { list: list!, level: ilvl, count: c[ilvl], ...(parts.length ? { parts } : {}), bullet, tail: l.suff === 'tab' ? '\t' : l.suff === 'space' ? ' ' : '', run: l.run };
  }

  format(numId: string, ilvl: number): string | undefined {
    return this.levels(numId)[ilvl]?.fmt;
  }

  /**
   * Count one numbered paragraph, in document order, and give the text Word draws before
   * it ("פרק ב", "2.3."), or undefined for a bullet, an empty number, or an unknown list.
   */
  next(numId: string, ilvl: number, section?: number): string | undefined {
    const num = this.nums[numId];
    const levels = this.levels(numId);
    const lvl = levels[ilvl];
    if (!lvl) return undefined;
    const c = (this.counters[num.abstract] ??= []), was = this.section.get(num.abstract);
    if (section !== undefined) this.section.set(num.abstract, section);
    if (was !== undefined && section !== undefined && was !== section && this.bySection.has(num.abstract)) c.length = 0;
    const key = `${numId}:${ilvl}`;
    if (num.overrides[ilvl] !== undefined && !this.started.has(key)) {
      c[ilvl] = num.overrides[ilvl] - 1;
      this.started.add(key);
    }
    c[ilvl] = (c[ilvl] ?? (levels[ilvl].start - 1)) + 1;
    // Deeper levels start over (lvlRestart 0 means never).
    for (let d = ilvl + 1; d < 9; d++) {
      const r = levels[d]?.restart;
      if (r === 0) continue;
      if (r === undefined || r - 1 <= ilvl) c[d] = undefined as unknown as number;
    }
    if (!lvl.fmt || lvl.fmt === 'bullet' || lvl.fmt === 'none' || !lvl.text) return undefined;
    const text = lvl.text.replace(/%([1-9])/g, (_m, k: string) => {
      const d = +k - 1;
      const v = c[d] ?? levels[d]?.start ?? 1;
      return formatNumber(v, lvl.legal ? 'decimal' : levels[d]?.fmt ?? 'decimal');
    }).trim();
    return text || undefined;
  }
}

const HEB_TENS: [number, string][] = [[90, 'צ'], [80, 'פ'], [70, 'ע'], [60, 'ס'], [50, 'נ'], [40, 'מ'], [30, 'ל'], [20, 'כ'], [10, 'י']];
const HEB_ONES = ['', 'א', 'ב', 'ג', 'ד', 'ה', 'ו', 'ז', 'ח', 'ט'];
const HEB_LETTERS = 'אבגדהוזחטיכלמנסעפצקרשת';

/** A number in Hebrew letters, as Word's hebrew1 writes it: 15 is טו, 16 is טז. */
export function hebrewNumber(n: number): string {
  if (n <= 0) return String(n);
  let out = '';
  let r = n;
  while (r >= 400) { out += 'ת'; r -= 400; }
  for (const [v, l] of [[300, 'ש'], [200, 'ר'], [100, 'ק']] as const) if (r >= v) { out += l; r -= v; }
  if (r === 15) return out + 'טו';
  if (r === 16) return out + 'טז';
  for (const [v, l] of HEB_TENS) if (r >= v) { out += l; r -= v; break; }
  return out + HEB_ONES[r];
}

const roman = (n: number) => {
  let out = '';
  for (const [v, s] of [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']] as const) {
    while (n >= v) { out += s; n -= v; }
  }
  return out;
};
const letters = (n: number, abc: string) => abc[(n - 1) % abc.length].repeat(Math.ceil(n / abc.length));

export function formatNumber(n: number, fmt: string): string {
  switch (fmt) {
    case 'hebrew1': return hebrewNumber(n);
    case 'hebrew2': return letters(n, HEB_LETTERS);
    case 'lowerLetter': return letters(n, 'abcdefghijklmnopqrstuvwxyz');
    case 'upperLetter': return letters(n, 'ABCDEFGHIJKLMNOPQRSTUVWXYZ');
    case 'lowerRoman': return roman(n);
    case 'upperRoman': return roman(n).toUpperCase();
    case 'chicago': return letters(n, '*†‡§');
    default: return String(n);
  }
}

export interface NoteNumbering {
  labels: string[];
  /** Which of them are signs of the writer's own, not numbers. */
  own: boolean[];
  fmt: string;
  restart: string;
}

/**
 * The number Word shows on each footnote (or endnote) reference, in document order:
 * its format and where it starts again come from each section's footnotePr, falling back
 * to settings.xml. Pass the document as mammoth reads it, so the order is the same.
 */
export function noteNumbering(doc: string, settings: string, kind: 'footnote' | 'endnote'): NoteNumbering {
  type Pr = { fmt: string; restart: string; start: number };
  const pr = (xml: string): Partial<Pr> => {
    const block = xml.match(new RegExp(`<w:${kind}Pr>[\\s\\S]*?<\\/w:${kind}Pr>`))?.[0] ?? '';
    return {
      fmt: block.match(/<w:numFmt w:val="([^"]+)"/)?.[1],
      restart: block.match(/<w:numRestart w:val="([^"]+)"/)?.[1],
      start: num(block.match(/<w:numStart w:val="(\d+)"/)?.[1]),
    };
  };
  const base = merge<Partial<Pr>>({ fmt: kind === 'footnote' ? 'decimal' : 'lowerRoman', restart: 'continuous', start: 1 }, pr(settings)) as Pr;
  // A section ends with its sectPr; one inside a paragraph's properties closes that paragraph.
  const sections: (Pr & { end: number })[] = [];
  let body = 0;
  for (const m of doc.matchAll(/<w:sectPr(?: [^>]*)?\/>|<w:sectPr(?: [^>]*)?>[\s\S]*?<\/w:sectPr>/g)) {
    const close = doc.indexOf('</w:p>', m.index!);
    // The next one, looked for once: it is at the end of the file, past all the sections.
    if (body >= 0 && body <= m.index!) body = doc.indexOf('</w:body>', m.index!);
    const end = close >= 0 && (body < 0 || close < body) ? close : Infinity;
    sections.push({ end, ...(merge<Partial<Pr>>(base, pr(m[0])) as Pr) });
  }
  if (!sections.length) sections.push({ end: Infinity, ...base });
  const labels: string[] = [], own: boolean[] = [];
  let sec = 0;
  let last = -1;
  let n = sections[0].start;
  for (const m of doc.matchAll(new RegExp(`<w:${kind}Reference [^>]*>`, 'g'))) {
    while (sec < sections.length - 1 && m.index! > sections[sec].end) sec++;
    const s = sections[sec];
    if (last === -1) n = s.start;
    else if (s.restart === 'eachSect' && sec !== last) n = s.start;
    last = sec;
    // A sign of the writer's own (xml.ts, ownMarks) is not counted.
    const mark = m[0].match(/ w:mark="([^"]*)"/)?.[1];
    own.push(mark !== undefined);
    labels.push(mark !== undefined ? decode(mark) : formatNumber(n++, s.fmt));
  }
  return {
    labels, own,
    fmt: sections[sec].fmt,
    restart: sections.find((s) => s.restart !== 'continuous')?.restart ?? 'continuous',
  };
}

/** CSS list-style-type for a Word number format, or undefined to keep the default. */
export function listStyle(fmt: string | undefined): string | undefined {
  return ({ daf: 'pagehtml-daf', hebrew1: 'hebrew', hebrew2: 'hebrew', lowerLetter: 'lower-alpha', upperLetter: 'upper-alpha', lowerRoman: 'lower-roman', upperRoman: 'upper-roman' } as Record<string, string>)[fmt ?? ''];
}
