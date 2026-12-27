// How Word draws a run and a paragraph, as CSS in the format: fonts, sizes, colors,
// spacing, indents, borders. A style of Word's becomes a class with its name, and what a
// paragraph or a run adds to its style becomes a class after it, in a sheet made from the file
// (decisions 29 and 31): changing a style's rule changes all that is set in it.
import { BODY_JOINS, typeCss, typeCssSaid, typeLook, typeSaid } from './typography';
import { BASE_CSS } from '../../document/src/style';
import { likeName, likeOf, madeOf, scriptLike, singleLine } from '../../document/src/like';
import { linesCss } from '../../document/src/letters';
import { cssColor as hex } from './theme';
import { effectsOf } from './effects';
import { cssBorder, tabStops, type BorderLine, type ParaProps, type RunProps } from './word';

/** Word's twentieths of a point → pt. */
export const pt = (twips: number) => `${+(twips / 20).toFixed(2)}pt`;

// ---- Fonts ------------------------------------------------------------------------------

/** The fonts of the file's theme (theme1.xml): "minorBidi" → the family's name. */
export class Theme {
  private xml: Record<'major' | 'minor', string>;
  private colors: string;
  private held: Set<string>;
  /** `carried`: the fonts the file itself holds (fonts.ts), which its text may name. */
  constructor(xml: string | undefined, carried: { family: string }[] = []) {
    this.held = new Set(carried.map((f) => f.family.toLowerCase()));
    const part = (k: string) => (xml ?? '').match(new RegExp(`<a:${k}Font>[\\s\\S]*?</a:${k}Font>`))?.[0] ?? '';
    this.xml = { major: part('major'), minor: part('minor') };
    this.colors = (xml ?? '').match(/<a:clrScheme[ >][\s\S]*?<\/a:clrScheme>/)?.[0] ?? '';
  }
  holds(font: string): boolean { return this.held.has(font.toLowerCase()); }
  /** A color by its name in the theme, as six digits. */
  color(name: string): string | undefined {
    const own = ({ tx1: 'dk1', bg1: 'lt1', tx2: 'dk2', bg2: 'lt2' } as Record<string, string>)[name] ?? name;
    return own ? this.colors.match(new RegExp(`<a:${own}>\\s*<a:(?:srgbClr val|sysClr [^>]*lastClr)="([\\da-fA-F]{6})"`))?.[1] : undefined;
  }
  /** A font as readRunProps gives it: a name, or `theme:` and its place in the theme. */
  resolve(font: string | undefined): string | undefined {
    if (!font?.startsWith('theme:')) return font;
    const place = font.slice(6), block = this.xml[place.startsWith('major') ? 'major' : 'minor'];
    const face = (re: RegExp) => block.match(re)?.[1] || undefined;
    if (/EastAsia$/i.test(place)) return face(/<a:ea typeface="([^"]+)"/);
    return /Bidi$/i.test(place)
      ? face(/<a:cs typeface="([^"]+)"/) ?? face(/<a:font script="Hebr" typeface="([^"]+)"/)
      : face(/<a:latin typeface="([^"]+)"/);
  }
  /** The name in our theme (theme.ts) a font of Word's theme goes by. */
  nameOf(font: string | undefined): string | undefined {
    if (!font?.startsWith('theme:') || /EastAsia$/i.test(font) || !this.resolve(font)) return undefined;
    const name = `--pagehtml-theme-${font.startsWith('major', 6) ? 'heading' : 'body'}-font${/Bidi$/i.test(font) ? '-complex' : ''}`;
    this.named.add(name);
    return name;
  }
  private named = new Set<string>();
  /** The fonts of the theme as our theme has them, when any text asks for one by its place there. */
  fontCss(): Record<string, string> {
    if (!this.named.size) return {};
    return Object.fromEntries((['major', 'minor'] as const).flatMap((k) => ['HAnsi', 'Bidi'].flatMap((s) => {
      const f = this.resolve(`theme:${k}${s}`), name = `--pagehtml-theme-${k === 'major' ? 'heading' : 'body'}-font${s === 'Bidi' ? '-complex' : ''}`;
      return f ? [[name, familyCss(f, s === 'HAnsi' ? scriptOfFont(f) : undefined, this.holds(f))], [`${name}-source`, wordFont(f)]] : [];
    })));
  }
}

/** What stands for a font that is not one of Word's own (document's like.ts), by name. */
const LIKE: [RegExp, string][] = [
  [/rashi|rashy|רש"?י/i, 'Noto Rashi Hebrew'],
];
/** `cover`: a family with the letters of the text, when it is in a script those above lack. */
/** Families that may be in a document as they are: the app's own, which a file it wrote names. */
const FREE = new Set(['David Libre', 'Miriam Libre', 'Frank Ruhl Libre', 'Tinos', 'Arimo', 'Cousine', 'Carlito', 'Caladea', 'Gelasio', 'Noto Serif Hebrew', 'Noto Serif', 'Noto Rashi Hebrew', 'Amiri', 'Noto Serif Devanagari', 'Noto Serif Thai', 'Yusei Magic', 'Gowun Batang', 'ZCOOL XiaoWei']);
export const standIn = (font: string, script?: string) => { const cover = script && scriptLike(font, script); return (FREE.has(font) || madeOf(font) ? font : undefined) ?? LIKE.find(([re]) => re.test(font))?.[1] ?? asLike(font) ?? cover ?? 'Frank Ruhl Libre'; };
const asLike = (font: string) => { const l = likeOf(font); return l && likeName(l); };

/**
 * Scripts past Hebrew, Latin, Greek and Russian: a free family that has their letters, which
 * goes in the chain of any run that holds them, and the languages written in them, the first
 * being what a run says when the file gives it another. `east`: drawn with Word's East Asian font.
 */
const SCRIPTS: { letters: RegExp; family: string; langs: RegExp; lang: string; east?: true }[] = [
  { letters: /[\u060c\u061b\u061f\u0660-\u066d\u0620-\u064a\u066e-\u06d3\u0750-\u077f\ufb50-\ufdff\ufe70-\ufefc]/, family: 'Amiri', langs: /^(ar|fa|ur|ps|sd|ug|ku)\b/i, lang: 'ar' },
  { letters: /[\u0904-\u0939\u0958-\u0961\u0972-\u097f]/, family: 'Noto Serif Devanagari', langs: /^(hi|mr|ne|sa|kok)\b/i, lang: 'hi' },
  { letters: /[\u0e01-\u0e3a\u0e40-\u0e4e]/, family: 'Noto Serif Thai', langs: /^th\b/i, lang: 'th' },
  { letters: /[\u3041-\u30ff\uff66-\uff9f]/, family: 'Yusei Magic', langs: /^ja\b/i, lang: 'ja', east: true },
  { letters: /[\u1100-\u11ff\u3131-\u318e\uac00-\ud7a3]/, family: 'Gowun Batang', langs: /^ko\b/i, lang: 'ko', east: true },
  // With the punctuation, the wide space and the wide digits and letters all three write: a run may hold those alone.
  { letters: /[\u3000-\u303f\u3400-\u9fff\uf900-\ufad9\uff01-\uff65\uffe0-\uffe6]/, family: 'ZCOOL XiaoWei', langs: /^(zh|ja|ko)\b/i, lang: 'zh', east: true },
];
/** Text with no letter of those and none of Hebrew: digits, spaces, signs, Latin. Its font alone says whose it is (scriptOfFont). */
const PLAIN: (typeof SCRIPTS)[number] = { letters: /$^/, family: '', langs: /^/, lang: '', east: true };
/** The script a run's text needs a family for, if it is one of those. */
export const scriptOfRun = (text: string) => SCRIPTS.find((s) => s.letters.test(text)) ?? (text && !/[\u0590-\u05ff\ufb1d-\ufb4f]/.test(text) ? PLAIN : undefined);
export type RunScript = ReturnType<typeof scriptOfRun>;
/** Word's fonts of a script, by either of their names, and any whose name is written in it. */
const FONTS: [RegExp, string][] = [
  [/arabic|sakkal|nastal|naskh|quran|[\u0620-\u064a]/i, 'Amiri'],
  [/^@?(ms p?(gothic|mincho)|ms ui gothic|yu (gothic|mincho)|meiryo|hg)|[\u3041-\u30ff]|明朝|游/i, 'Yusei Magic'],
  [/^@?(malgun|batang|gulim|dotum|gungsuh)|[\uac00-\ud7a3]/i, 'Gowun Batang'],
  [/^@?(n?simsun|simhei|fangsong|kaiti|dengxian|p?mingliu|microsoft (yahei|jhenghei)|st(xihei|song|heiti|kaiti|fangsong|zhongsong))|[\u3400-\u9fff]/i, 'ZCOOL XiaoWei'],
];
/** The family that stands for such a font where the text does not say its script: Word writes the digits and the spaces in Chinese text as runs of their own. */
const scriptOfFont = (font: string): string | undefined => (standIn(font) === 'Frank Ruhl Libre' && !FREE.has(font) ? FONTS.find(([re]) => re.test(font))?.[1] : undefined);
/**
 * The chain a document is written with. A family in the format is one the file carries, and
 * most of Word's are not at hand, so the chain names what stands for it;
 * then families that cover what it lacks (Latin, cantillation). `held`: the Word file has the font itself, which comes first.
 */
export const familyOf = (font: string, cover?: string, held?: boolean): string[] => [...new Set([...(held ? [bare(font)] : []), standIn(font, cover), 'Tinos as Times New Roman', 'Noto Serif Hebrew', ...(cover ? [scriptLike(font, cover)] : [])])];
const familyCss = (font: string, cover?: string, held?: boolean) => familyOf(font, cover, held).map((f) => `"${f}"`).join(', ');
/** A look's font: the theme's by its name, and any other with its chain. With a family for letters of its own, all of the chain. */
const fontOf = (look: Pick<Look, 'font' | 'held' | 'themed' | 'cover'>): Decls => (look.themed && !look.cover ? { 'font-family': `var(${look.themed})` } : { 'font-family': familyCss(look.font, look.cover, look.held), '--pagehtml-source-font': wordFont(look.font) });
/** With nothing that a sheet reads as its own. */
export const bare = (font: string) => font.replace(/["\\<>{};]/g, '');
/** Word's own name of the font, kept beside the chain: export and a machine that has it need it. */
const wordFont = (font: string) => `"${bare(font)}"`;

// ---- Runs -------------------------------------------------------------------------------

/** A run as Word draws it: the props of its script, resolved through its styles. */
export interface Look {
  font: string;
  /** The Word file holds the font itself. */
  held?: boolean;
  /** The font is the theme's: the name it goes by there. */
  themed?: string;
  /** A family with the letters of its text, when it is in a script of its own (SCRIPTS). */
  cover?: string;
  /** The font its lines are as high as, when most of its text is in another one (a character style's). */
  tallAs?: string;
  /** Half-points. */
  size: number;
  color?: string;
  background?: string;
  /** Twentieths of a point after each letter. */
  spacing: number;
  kern: boolean;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  /** Its line, when it is not a plain one, as declarations. */
  under?: string;
  strike: boolean;
  double?: boolean;
  caps?: 'upper' | 'small';
  /** Per cent of the letters' own width. */
  stretch?: number;
  /** Raised, or lowered below 0, by half-points. */
  position?: number;
  /** The line around it. */
  frame?: string;
  /** `text-shadow` and `-webkit-text-stroke`. */
  shadow?: string;
  edge?: string;
  /** What it asks of its font, and its emphasis mark (typography.ts), as CSS. */
  joins?: string; figures?: string; sets?: string; marks?: string;
  /** An effect Word has and the file does not. */
  lost?: true;
  raised?: 'superscript' | 'subscript';
  lang?: string;
}

/** What of a look a paragraph may say for all of its text: not what stands around words, or moves them off their line. */
export const ofBlock = (look: Look): Look => ({ ...look, background: undefined, strike: false, double: undefined, raised: undefined, position: undefined, frame: undefined });

/** Word's kinds of underline, of those CSS has; `heavy` ones are a tenth of the letters' size. */
function underOf(kind: string, color: string | undefined): string | undefined {
  const style = /double/i.test(kind) ? (/wav/i.test(kind) ? 'wavy' : 'double') : /wav/i.test(kind) ? 'wavy' : /^dotted/.test(kind) ? 'dotted' : /dash/i.test(kind) ? 'dashed' : 'solid';
  const css = linesCss([{ line: 'underline', style, ...(color ? { color } : {}), ...(/thick|heavy/i.test(kind) ? { thick: 0.1 } : {}), ...(kind === 'words' ? { words: true } : {}) }]);
  return css.length === 1 && css[0] === 'text-decoration: underline' ? undefined : css.join('; ');
}
/** Kinds the nearest of CSS's stands for. */
export const NEAR_LINE = /^(dash(Long|Dot|DotDot)|dotD|wavyDouble)/i;

const HIGHLIGHT: Record<string, string> = {
  black: '#000', blue: '#00f', cyan: '#0ff', green: '#0f0', magenta: '#f0f', red: '#f00', yellow: '#ff0', white: '#fff',
  darkBlue: '#000080', darkCyan: '#008080', darkGreen: '#008000', darkMagenta: '#800080', darkRed: '#800000', darkYellow: '#808000', darkGray: '#808080', lightGray: '#c0c0c0',
};

/**
 * `complex`: a run in Hebrew, in another complex script or marked right to left, which takes
 * Word's complex-script font, size, bold and italic. `script`: that of its text, when it is one of SCRIPTS.
 */
export function lookOf(p: RunProps, complex: boolean, theme: Theme, script?: RunScript): Look {
  const size = (complex ? p.csSize ?? p.size : p.size) ?? 20, byFont = script === PLAIN;
  if (byFont) script = undefined;
  const plain = hex(p.color), fx = effectsOf(p, theme, size, plain ?? '#000'), color = fx.ink ?? plain, under = p.underline && p.underline !== 'none' ? underOf(p.underline, hex(p.underColor)) : undefined;
  const frame = p.frame && !/^(nil|none)$/.test(p.frame.style) ? cssBorder(p.frame.style, p.frame.size) : undefined;
  const east = script?.east && !complex;
  const said = east ? p.eaLang : complex ? p.csLang : p.lang;
  // A file sets one language for each kind of script, often its writer's own: text in another script says which it is.
  const lang = script && !(said && script.langs.test(said)) ? script.lang : said;
  // Chinese characters alone, in a file that says they are Japanese or Korean, take a font of that language.
  if (script?.lang === 'zh' && said) script = SCRIPTS.find((s) => s.east && s.lang !== 'zh' && s.langs.test(said)) ?? script;
  const named = east && theme.resolve(p.eaFont) ? undefined : theme.nameOf(complex ? p.csFont ?? p.font : p.font ?? p.csFont);
  const font = (east ? theme.resolve(p.eaFont) : undefined) ?? theme.resolve(complex ? p.csFont ?? p.font : p.font ?? p.csFont) ?? 'Times New Roman';
  // The theme's font has its family in the theme itself (fontCss).
  const cover = script?.family ?? (byFont && !named ? scriptOfFont(font) : undefined);
  return {
    ...(named ? { themed: named } : {}),
    font,
    ...(theme.holds(font) ? { held: true } : {}),
    ...(cover ? { cover } : {}),
    size,
    ...(color && color !== '#000000' ? { color } : {}),
    ...(HIGHLIGHT[p.highlight ?? ''] ?? hex(p.shade) ? { background: HIGHLIGHT[p.highlight ?? ''] ?? hex(p.shade) } : {}),
    spacing: p.spacing ?? 0,
    // Word kerns from a size up (w:kern, in half-points); 0 is never.
    kern: !!p.kern && size >= p.kern,
    bold: (complex ? p.csBold : p.bold) === true,
    italic: (complex ? p.csItalic : p.italic) === true,
    underline: !!p.underline && p.underline !== 'none',
    ...(under ? { under } : {}),
    strike: p.strike === true || p.dstrike === true,
    ...(p.dstrike ? { double: true } : {}),
    ...(p.caps ? { caps: 'upper' as const } : p.smallCaps ? { caps: 'small' as const } : {}),
    ...(p.scale && p.scale !== 100 ? { stretch: p.scale } : {}),
    ...(p.position ? { position: p.position } : {}),
    ...(frame ? { frame: `${+frame.width.toFixed(3)}pt ${frame.css} ${(hex(p.frame!.color) ?? '#000').replace(/^#000000$/, '#000')}` } : {}),
    ...(fx.shadow ? { shadow: fx.shadow } : {}), ...(fx.edge ? { edge: fx.edge } : {}), ...(fx.lost ? { lost: true as const } : {}), ...typeLook(p),
    ...(p.raise === 'superscript' || p.raise === 'subscript' ? { raised: p.raise } : {}),
    ...(lang ? { lang } : {}),
  };
}

/**
 * What a character style itself says of runs of one script; the rest is their paragraph's.
 * Raising is left out: it is an element (sup, sub), and mammoth raises a call to a note by itself.
 */
export function charLook(p: RunProps, complex: boolean, theme: Theme): Partial<Look> {
  const all = lookOf(p, complex, theme), out: Partial<Look> = {};
  if (complex ? p.csFont : p.font) { out.font = all.font; out.held = all.held; if (all.themed) out.themed = all.themed; }
  if (complex ? p.csSize : p.size) out.size = all.size;
  if (p.color || p.ink || p.old) out.color = all.color;
  if (p.highlight || p.shade) out.background = all.background;
  if (p.spacing !== undefined) out.spacing = all.spacing;
  if (p.kern !== undefined && (p.kern === 0 || out.size)) out.kern = all.kern;
  if ((complex ? p.csBold : p.bold) !== undefined) out.bold = all.bold;
  if ((complex ? p.csItalic : p.italic) !== undefined) out.italic = all.italic;
  if (p.underline !== undefined) { out.underline = all.underline; out.under = all.under; }
  if (p.caps !== undefined || p.smallCaps !== undefined) out.caps = all.caps;
  if (p.scale !== undefined) out.stretch = all.stretch;
  if (p.position !== undefined) out.position = all.position;
  if (p.frame) out.frame = all.frame;
  if (p.shadow || p.glow || p.old) out.shadow = all.shadow;
  if (p.edge || p.old) out.edge = all.edge;
  Object.assign(out, typeSaid(p));
  return out;
}

export type Decls = Record<string, string>;
export const write = (d: Decls) => Object.entries(d).map(([k, v]) => `${k}: ${v}`).join('; ');

const capsCss = (caps: Look['caps'], was?: Look['caps']): Decls => ({ ...(caps === 'upper' || was === 'upper' ? { 'text-transform': caps === 'upper' ? 'uppercase' : 'none' } : {}), ...(caps === 'small' || was === 'small' ? { 'font-variant-caps': caps === 'small' ? 'small-caps' : 'normal' } : {}) });
/** Declarations as one string → each by its name. */
const declsOf = (css: string): Decls => Object.fromEntries(css.split('; ').map((d) => { const k = d.indexOf(': '); return [d.slice(0, k), d.slice(k + 2)]; }));
/** A line that no element of HTML says, `was` said by the same element already. A double line through the text is said here, and what is under it by its element (runLines). */
const lineCss = (look: Look, was?: Partial<Look>): Decls =>
  look.double ? declsOf(linesCss([{ line: 'line-through', style: 'double' }]).join('; ')) : look.underline && look.under !== was?.under ? declsOf(look.under ?? 'text-decoration: underline') : {};

/** What a run's look adds to the block it is in. Bold, italic, lines and raising go in elements, not here, but for turning the block's own off. */
export function runCss(look: Look, base: Look): Decls {
  const d: Decls = {};
  if (look.font !== base.font || look.cover !== base.cover || look.themed !== base.themed) Object.assign(d, fontOf(look));
  if (look.size !== base.size) d['font-size'] = `${look.size / 2}pt`;
  if (look.color !== base.color) d.color = look.color ?? '#000';
  if (look.background !== base.background) d['background-color'] = look.background ?? 'transparent';
  if (look.spacing !== base.spacing) d['letter-spacing'] = look.spacing ? pt(look.spacing) : 'normal';
  if (look.kern !== base.kern) d['font-kerning'] = look.kern ? 'normal' : 'none';
  if (base.bold && !look.bold) d['font-weight'] = 'normal';
  if (base.italic && !look.italic) d['font-style'] = 'normal';
  if (look.caps !== base.caps) Object.assign(d, capsCss(look.caps, base.caps));
  if (look.stretch !== base.stretch) d['--pagehtml-letter-width'] = `${look.stretch ?? 100}%`;
  if (look.position !== base.position) d['vertical-align'] = look.position ? pt(look.position * 10) : 'baseline';
  if (look.frame !== base.frame) d.outline = look.frame ?? 'none';
  if (look.shadow !== base.shadow) d['text-shadow'] = look.shadow ?? 'none';
  if (look.edge !== base.edge) d['-webkit-text-stroke'] = look.edge ?? '0';
  Object.assign(d, typeCss(look, base));
  if (base.underline && !look.underline) d['text-decoration'] = 'none';
  Object.assign(d, lineCss(look, base));
  return d;
}

/** The rule of a character style. */
export function charCss(look: Partial<Look>): Decls {
  const d: Decls = {};
  if (look.font) Object.assign(d, fontOf({ font: look.font, held: look.held, themed: look.themed }));
  if (look.size) d['font-size'] = `${look.size / 2}pt`;
  if ('color' in look) d.color = look.color ?? '#000';
  if ('background' in look) d['background-color'] = look.background ?? 'transparent';
  if (look.spacing !== undefined) d['letter-spacing'] = look.spacing ? pt(look.spacing) : 'normal';
  if (look.kern !== undefined) d['font-kerning'] = look.kern ? 'normal' : 'none';
  if (look.bold !== undefined) d['font-weight'] = look.bold ? 'bold' : 'normal';
  if (look.italic !== undefined) d['font-style'] = look.italic ? 'italic' : 'normal';
  if (look.underline !== undefined) Object.assign(d, look.underline ? declsOf(look.under ?? 'text-decoration: underline') : { 'text-decoration': 'none' });
  if ('caps' in look) Object.assign(d, look.caps ? capsCss(look.caps) : { 'text-transform': 'none', 'font-variant-caps': 'normal' });
  if ('stretch' in look) d['--pagehtml-letter-width'] = `${look.stretch ?? 100}%`;
  if (look.position) d['vertical-align'] = pt(look.position * 10);
  if (look.frame) d.outline = look.frame;
  if ('shadow' in look) d['text-shadow'] = look.shadow ?? 'none';
  if ('edge' in look) d['-webkit-text-stroke'] = look.edge ?? '0';
  Object.assign(d, typeCssSaid(look));
  return d;
}

// ---- Paragraphs -------------------------------------------------------------------------

/** Word's "auto" space around a paragraph (from HTML), twentieths of a point. */
const AUTO_SPACE = 280;

/** All of a run's look, for one whose block is not known. */
export const wholeRunCss = (look: Look): Decls => ({
  ...fontOf(look), 'font-size': `${look.size / 2}pt`, color: look.color ?? '#000',
  ...(look.background ? { 'background-color': look.background } : {}),
  'letter-spacing': look.spacing ? pt(look.spacing) : 'normal', 'font-kerning': look.kern ? 'normal' : 'none',
  'font-weight': look.bold ? 'bold' : 'normal', 'font-style': look.italic ? 'italic' : 'normal',
  ...capsCss(look.caps), ...(look.stretch ? { '--pagehtml-letter-width': `${look.stretch}%` } : {}), ...(look.position ? { 'vertical-align': pt(look.position * 10) } : {}), ...(look.frame ? { outline: look.frame } : {}),
  ...(look.shadow ? { 'text-shadow': look.shadow } : {}), ...(look.edge ? { '-webkit-text-stroke': look.edge } : {}), ...typeCss(look),
  ...lineCss(look, { under: undefined }),
});

const lineOf = (l: Look): string => {
  const line = l.double ? linesCss([{ line: 'line-through', style: 'double' }]).join('; ') : l.underline ? l.under ?? 'text-decoration: underline' : l.strike ? 'text-decoration: line-through' : 'text-decoration: none';
  return l.strike && l.underline && !l.double ? line.replace(/^(text-decoration(?:-line)?: [^;]*)underline/, '$1underline line-through') : line;
};
/** What a run had of the look it was given another for: every property that changed, with the value it had. */
export function wasCss(now: Look, old: Look): Decls {
  const d: Decls = {}, sized = (l: Look) => l.size * (l.raised ? 0.65 : 1);
  if (now.font !== old.font || now.cover !== old.cover || now.themed !== old.themed) Object.assign(d, fontOf(old));
  if (sized(now) !== sized(old)) d['font-size'] = `${+(sized(old) / 2).toFixed(3)}pt`;
  if (now.color !== old.color) d.color = old.color ?? '#000';
  if (now.background !== old.background) d['background-color'] = old.background ?? 'transparent';
  if (now.spacing !== old.spacing) d['letter-spacing'] = old.spacing ? pt(old.spacing) : 'normal';
  if (now.kern !== old.kern) d['font-kerning'] = old.kern ? 'normal' : 'none';
  if (now.bold !== old.bold) d['font-weight'] = old.bold ? 'bold' : 'normal';
  if (now.italic !== old.italic) d['font-style'] = old.italic ? 'italic' : 'normal';
  if (now.caps !== old.caps) Object.assign(d, capsCss(old.caps, now.caps));
  if (now.stretch !== old.stretch) d['--pagehtml-letter-width'] = `${old.stretch ?? 100}%`;
  if (now.position !== old.position || now.raised !== old.raised) d['vertical-align'] = old.raised ? { superscript: 'super', subscript: 'sub' }[old.raised] : old.position ? pt(old.position * 10) : 'baseline';
  if (now.raised && !old.raised) d['line-height'] = 'inherit';
  if (now.frame !== old.frame) d.outline = old.frame ?? 'none';
  if (now.shadow !== old.shadow) d['text-shadow'] = old.shadow ?? 'none';
  if (now.edge !== old.edge) d['-webkit-text-stroke'] = old.edge ?? '0';
  Object.assign(d, typeCss(old, now));
  if (lineOf(now) !== lineOf(old)) Object.assign(d, declsOf(lineOf(old)));
  return d;
}

export const spaceBefore = (p: ParaProps) => (p.autoBefore ? AUTO_SPACE : p.before ?? 0);
export const spaceAfter = (p: ParaProps) => (p.autoAfter ? AUTO_SPACE : p.after ?? 0);

/** Word's single line is its font's own height (singleLine): the font of the paragraph's text, `font`. */
export function lineHeight(p: ParaProps, font: string): string {
  const line = p.line ?? 240, single = p.grid && p.snap !== false && p.east ? 1 : singleLine(font);
  if (p.lineRule === 'exact') return pt(line);
  // "At least" is the font's own line, and --pagehtml-line-height-min beside it.
  if (p.lineRule === 'atLeast') return `${single}`;
  return `${+((line / 240) * single).toFixed(4)}`;
}

export interface Placed {
  /** Space above and below, twentieths of a point, with its neighbours' reckoned in. */
  before: number;
  after: number;
  align: string;
  /** From the edges of what holds it, at the side lines start and at the other. */
  start: number;
  end: number;
  first: number;
  /** Sides of Word's border that are drawn: paragraphs with one border are one box. */
  top: boolean;
  bottom: boolean;
  rtl: boolean;
  /** Its number stands in its first line, and its stops are its own: an item inside it says what it has. */
  inside?: boolean;
  tabbed?: boolean;
}

const LEADERS: Record<string, string> = { dot: 'dotted', middleDot: 'dotted', hyphen: 'dashed', underscore: 'solid', heavy: 'solid' };
const STOPS: Record<string, string> = { center: 'center', right: 'end', end: 'end', decimal: 'decimal' };

const borderWidth = (b: BorderLine | undefined) => (b && b.style !== 'nil' && b.style !== 'none' ? cssBorder(b.style, b.size).width : 0);

export function paraCss(p: ParaProps, look: Look, at: Placed): Decls {
  const d: Decls = {
    ...fontOf(look), 'font-size': `${look.size / 2}pt`, 'line-height': lineHeight(p, look.tallAs ?? look.font),
  };
  if (p.lineRule === 'atLeast' && p.line) d['--pagehtml-line-height-min'] = pt(p.line);
  // What a line has over its font's own height may stand past the foot of a page in Word.
  if (p.lineRule !== 'exact' && p.lineRule !== 'atLeast' && (p.line ?? 240) > 240 && !(p.grid && p.snap !== false)) d['--pagehtml-line-height-fit'] = `${singleLine(look.tallAs ?? look.font)}`;
  if (look.color) d.color = look.color;
  if (look.spacing) d['letter-spacing'] = pt(look.spacing);
  if (look.kern) d['font-kerning'] = 'normal';
  if (look.bold) d['font-weight'] = 'bold';
  if (look.italic) d['font-style'] = 'italic';
  if (look.underline) Object.assign(d, declsOf(look.under ?? 'text-decoration: underline'));
  Object.assign(d, capsCss(look.caps));
  if (look.stretch) d['--pagehtml-letter-width'] = `${look.stretch}%`;
  if (look.shadow) d['text-shadow'] = look.shadow;
  if (look.edge) d['-webkit-text-stroke'] = look.edge;
  Object.assign(d, typeCss(look));
  if (at.align !== 'start') d['text-align'] = at.align;
  let { start, end } = at;
  const b = p.border ?? {};
  // Word's sides are the page's; its border stands outside the indent, the format's inside the margin.
  for (const side of ['top', 'bottom', 'left', 'right'] as const) {
    const line = b[side], w = borderWidth(line);
    if (!w || !line || (side === 'top' && !at.top) || (side === 'bottom' && !at.bottom)) continue;
    d[`border-${side}`] = `${+w.toFixed(3)}pt ${cssBorder(line.style, line.size).css}${hex(line.color) ? ` ${hex(line.color)}` : ''}`;
    if (line.space) d[`padding-${side}`] = `${line.space}pt`;
    const out = (w + line.space) * 20;
    if (side === (at.rtl ? 'right' : 'left')) start -= out;
    if (side === (at.rtl ? 'left' : 'right')) end -= out;
  }
  if (at.before) d['margin-top'] = pt(at.before);
  if (at.after) d['margin-bottom'] = pt(at.after);
  if (start) d['margin-inline-start'] = pt(start);
  if (end) d['margin-inline-end'] = pt(end);
  if (at.first) d['text-indent'] = pt(at.first);
  const tabs = tabStops(p.tabList);
  if (tabs.length) d['--pagehtml-tab-stops'] = tabs.map((t) => [pt(t.pos), STOPS[t.val], LEADERS[t.leader ?? '']].filter(Boolean).join(' ')).join(', ');
  if (hex(p.shade)) d['background-color'] = hex(p.shade)!;
  if (p.keepNext) d['break-after'] = 'avoid';
  if (p.keepLines) d['break-inside'] = 'avoid';
  if (p.noHyphens) d.hyphens = 'manual';
  // Word fits the font's own line to the grid and then takes its multiple: the same as a step that is the multiple's.
  if (p.grid !== undefined) d['line-height-step'] = p.snap === false || p.lineRule === 'exact' ? '0' : pt(p.grid * (p.line && (p.lineRule ?? 'auto') === 'auto' ? p.line / 240 : 1)) || '0';
  if (at.align === 'justify') {
    if (/istribute$/.test(p.jc ?? '')) d['text-justify'] = 'inter-character';
    if (p.jc === 'distribute') d['text-align-last'] = 'justify';
    const kashida = /^(low|medium|high)Kashida$/.exec(p.jc ?? '')?.[1];
    if (kashida) d['--pagehtml-kashida'] = kashida;
  }
  if (p.lastCenter) d['text-align-last'] = 'center';
  if (p.uncounted) d['--pagehtml-line-count'] = 'none';
  if (p.han) {
    const [latin, digits] = [p.roomLatin !== false, p.roomDigits !== false];
    if (!latin || !digits) d['text-autospace'] = latin ? 'ideograph-alpha' : digits ? 'ideograph-numeric' : 'no-autospace';
    if (p.hangs === false) d['hanging-punctuation'] = 'none';
    // Word's rules of a line's start and end, off by themselves, have no word in CSS that leaves Latin whole.
    if (p.kinsoku === false && p.wholeWords === false) d['line-break'] = 'anywhere';
  }
  if (p.wholeWords === false) d['word-break'] = 'break-all';
  if (p.mirror) d['--pagehtml-mirror-margins'] = 'auto';
  if (p.widowControl === false) { d.orphans = '1'; d.widows = '1'; }
  return d;
}

// ---- The sheet --------------------------------------------------------------------------

const BLOCKS = 'p, h1, h2, h3, h4, h5, h6, li';

/** What a paragraph hands down to an item inside it, so that every style says it. */
const INHERITED = ['color', 'letter-spacing', 'font-kerning', 'font-weight', 'font-style', 'text-align', 'text-indent', '--pagehtml-line-height-min', '--pagehtml-line-height-fit', 'orphans', 'widows'];
/** And, in a file whose styles say anything of them, its capitals and their width. */
const LETTERS = ['text-transform', 'font-variant-caps', '--pagehtml-letter-width'], TYPE = ['font-variant-ligatures', 'font-variant-numeric', 'font-feature-settings', 'text-emphasis-style'];
/** What a file with Chinese or Japanese says of all of it: Word's own way. */
export const HAN_BODY: Decls = { 'text-autospace': 'normal', 'hanging-punctuation': 'allow-end' };
/** A font of the theme over a style's own: no name of Word's beside it. */
const NO_FONT = '""';
const INITIAL: Decls = { ...HAN_BODY, '--pagehtml-source-font': NO_FONT, 'word-break': 'normal', 'line-break': 'auto', 'font-variant-ligatures': BODY_JOINS, 'font-variant-numeric': 'normal', 'font-feature-settings': 'normal', 'text-emphasis-style': 'none', 'line-height-step': 'inherit', 'text-justify': 'auto', 'text-align-last': 'auto', '--pagehtml-kashida': 'none', '--pagehtml-line-count': 'auto', '--pagehtml-mirror-margins': 'none', '--pagehtml-tab-stops': 'none', '--pagehtml-line-height-min': 'none', '--pagehtml-line-height-fit': 'none', 'list-style-position': 'outside', 'list-style-type': 'decimal', 'counter-set': 'none', 'font-weight': 'normal', 'font-style': 'normal', 'text-decoration': 'none', 'text-decoration-thickness': 'auto', 'text-decoration-skip-spaces': 'none', 'text-transform': 'none', 'font-variant-caps': 'normal', '--pagehtml-letter-width': '100%', 'text-align': 'start', color: '#000', 'letter-spacing': 'normal', 'font-kerning': 'none', 'break-after': 'auto', 'break-inside': 'auto', hyphens: 'auto', orphans: '2', widows: '2', 'background-color': 'transparent', 'border-top': 'none', 'border-bottom': 'none', 'border-left': 'none', 'border-right': 'none' };
const initial = (k: string) => INITIAL[k] ?? '0';

/** Names that are not a style's: the looks', and those the converter gives to what is not one. */
const TAKEN = /^(?:[pstn]?\d.*|tab|word-toc)$/;
/** A style's name as a class: "heading 1" → heading-1, "כותרת 1" → כותרת-1. */
const classOf = (title: string) => {
  const name = title.toLowerCase().replace(/[^\p{L}\p{N}]+/gu, '-').replace(/^-|-$/g, '') || 'style';
  return TAKEN.test(name) ? `style-${name}` : name;
};
/** As a CSS string: gershayim (רש"י) stay as they are, and what could end the string, the rule or the sheet is left out. */
export const quoted = (t: string) => { const s = t.replace(/[\\<>{};\n\r]/g, ''); return s.includes('"') ? `'${s.replace(/'/g, '׳')}'` : `"${s}"`; };

interface NamedStyle { name: string; css: Decls; title: string; parent?: string; used: boolean }

/** The file's sheet: a class for each style in use, with all it says, and after them one for each look a paragraph or a run adds to its style, in the order they come. */
export class Sheet {
  private styles = new Map<string, NamedStyle>();
  private taken = new Set<string>();
  private names = new Map<string, string>();
  private order: { name: string; css: string }[] = [];
  private seq = { p: 0, t: 0, s: 0 };
  private markers = new Map<string, string>();
  /** The colors and fonts the file names once. */
  theme: () => Decls = () => ({});
  /** What the file's body says beside its text's look: its counters, its fixed stops. */
  body: Decls = {};
  /** There are tabs in the text. */
  tabs = false;
  /** Paragraph styles a running head draws the text of (STYLEREF), by key: the string they set. */
  private strings = new Map<string, string>();
  /** Named strings of the numbers of headings, with what stands between one and the page's number. `says`: the counters, once they are known. */
  readonly chapters = new Map<string, { key: string; name: string; after: string; says?: string }>();

  /** The rules of the table styles. */
  tables: () => string[] = () => [];
  /** A name no other class has. */
  free(name: string): string {
    let out = name;
    for (let n = 2; this.taken.has(out); n++) out = `${name}-${n}`;
    this.taken.add(out);
    return out;
  }
  /** `key`: the paragraph or character style's; `parent`: the name of the style it is based on. */
  define(key: string, title: string, parent: string | undefined, css: Decls) {
    let name = classOf(title);
    for (let n = 2, first = name; this.taken.has(name); n++) name = `${first}-${n}`;
    this.taken.add(name);
    this.styles.set(key, { name, css, title, parent, used: false });
  }

  /** The classes of a paragraph with these properties: its style's, and one for what it does not have from there. `over`: what it says over the item it is in, even when that is the initial value. */
  para(d: Decls, key: string, over: Decls = {}): string {
    const style = this.styles.get(key)!, own: Decls = {};
    style.used = true;
    for (const [k, v] of Object.entries(d)) if ((style.css[k] ?? initial(k)) !== v) own[k] = v;
    // What the style sets and this paragraph does not have goes back to its initial value.
    for (const k of Object.keys(style.css)) if (d[k] === undefined && style.css[k] !== initial(k)) own[k] = initial(k);
    return [style.name, this.name('p', { ...own, ...over })].filter(Boolean).join(' ');
  }
  /** The classes of a run: its character style's, when that says something, and one for what it adds. */
  run(d: Decls, key?: string): string | undefined {
    const style = key === undefined ? undefined : this.styles.get(key);
    const named = style && Object.keys(style.css).length ? style : undefined;
    if (named) named.used = true;
    return [named?.name, this.name('t', d)].filter(Boolean).join(' ') || undefined;
  }

  /** The class of a character style alone. */
  named(key?: string): string {
    const style = key === undefined ? undefined : this.styles.get(key);
    if (!style || !Object.keys(style.css).length) return '';
    style.used = true;
    return style.name;
  }

  /** The class of a numbered paragraph: how it counts, and what its number says and looks like. */
  marker(d: Decls, mark: Decls): string {
    const name = `n${this.markers.size + 1}`, css = [Object.keys(d).length ? `.NAME { ${write(d)}; }` : '', Object.keys(mark).length ? `.NAME::marker { ${write(mark)}; }` : ''].filter(Boolean).join('\n');
    if (!this.markers.has(css)) this.markers.set(css, name);
    return this.markers.get(css)!;
  }

  /** The class of a section: its page, its columns, how far its text stands from the main one's sides. */
  section(d: Decls): string | undefined { return this.name('s', d); }
  /** The named string the paragraphs of a style set, for a running head that draws it. */
  string(key: string): string | undefined {
    const style = this.styles.get(key);
    if (!style) return undefined;
    this.strings.set(key, `text-of-${style.name}`);
    return this.strings.get(key);
  }

  /** The named string of the number of a style's headings, and of what follows it. */
  chapter(key: string, after = ''): string | undefined {
    const style = this.styles.get(key), id = `${key}|${after}`;
    if (!style) return undefined;
    if (!this.chapters.has(id)) { const n = [...this.chapters.values()].filter((c) => c.key === key).length; this.chapters.set(id, { key, name: `number-of-${style.name}${n ? `-${n + 1}` : ''}`, after }); }
    return this.chapters.get(id)!.name;
  }
  private sets(key: string): Decls {
    const own = this.strings.get(key), all = [...(own ? [`${own} content(text)`] : []), ...[...this.chapters.values()].filter((c) => c.key === key && c.says).map((c) => `${c.name} ${c.says}${c.after ? ` "${c.after}"` : ''}`)];
    return all.length ? { 'string-set': all.join(', ') } : {};
  }

  private name(kind: 'p' | 't' | 's', d: Decls): string | undefined {
    const css = write(d);
    if (!css) return undefined;
    let name = this.names.get(kind + css);
    if (!name) {
      name = `${kind}${++this.seq[kind]}`;
      this.names.set(kind + css, name);
      this.order.push({ name, css });
    }
    return name;
  }

  /** `base`: the key of the file's default paragraph style. */
  css(base: string, page?: string): string {
    const normal = this.styles.get(base)?.css ?? {};
    const text = Object.fromEntries(['font-family', 'font-size', 'line-height'].flatMap((k) => (normal[k] ? [[k, normal[k]]] : [])));
    return [
      BASE_CSS,
      ...(page ? [page] : []),
      ...(Object.keys(this.theme()).length ? [`:root { ${write(this.theme())}; }`] : []),
      `body { margin: 0;${write({ ...text, ...this.body }) ? ` ${write({ ...text, ...this.body })};` : ''} }`,
      ...(this.tabs ? ['.tab { white-space: pre; }'] : []),
      'blockquote, ol, ul { margin: 0; padding: 0; }',
      `${BLOCKS} { margin: 0; font-weight: normal; }`,
      // Word draws a raised letter at about two thirds of its size, and it moves no line.
      'sup, sub { font-size: 0.65em; line-height: 0; }',
      ...[...this.styles].filter(([, s]) => s.used).map(([key, s]) => `.${s.name} { ${write({ '--pagehtml-style-name': quoted(s.title), ...(s.parent ? { '--pagehtml-style-parent': quoted(s.parent) } : {}), ...s.css, ...this.sets(key) })}; }`),
      ...[...this.markers].map(([css, name]) => css.replaceAll('NAME', name)),
      ...this.order.map((c) => `.${c.name} { ${c.css}; }`),
      ...this.tables(),
    ].join('\n');
  }
}

/** The rule of a paragraph style: all of it, what it leaves as it is included. `letters`: some style of the file has capitals or letters of another width. `hyphens`: the file parts words. `type`: some style asks for forms of its font, or has emphasis marks. */
export function styleCss(p: ParaProps, look: Look, at: Placed, letters = false, hyphens = false, type = false): Decls {
  const d = paraCss(p, look, at);
  for (const k of [...INHERITED, ...(letters ? LETTERS : []), ...(type ? TYPE : []), ...(p.han ? ['text-autospace', 'hanging-punctuation', 'word-break', 'line-break'] : []), ...(hyphens ? ['hyphens'] : [])]) d[k] ??= initial(k);
  return d;
}
