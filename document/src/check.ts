// Whether a file is in the format: every "must" and "must not" in it.
// Two halves. Here: what is written, element by element and declaration by declaration, held
// against the lists of the format, whether or not it reaches anything on the page. From the
// reader (html.ts, page.ts): what only the whole document shows, such as a page reference
// with no target or columns inside columns. Reading a file never fails; this says what in it
// another reader may show otherwise. The report's keys name the rule and the item.
import { addressOf } from './marks';
import { isComment, isEndnote, isEndnotes, isNoteElement, isReviewRegion } from './roles';
import { COLOR_NAMES } from './color';
import { isMarkAttr, isWasAttr } from './was';
import { isCiteStyle, readCite } from './cite';
import { BLOCK_ID, blockIdOf } from './blockid';
import { readMath, type MathNode } from './math';
import { parse } from 'parse5';
import { ruleOf, UNTESTED, type Level } from './rules';
import { parseDeclarations, parseStylesheet, type Declaration, type Places } from './css';
import { splitCss, unquote } from './cssstring';
import { embeddedFonts, GENERIC, inRange, pick, ranges, usage, type AppFace, type EmbeddedFont } from './fonts';
import { PROFILE_VERSION, readTree, type HtmlNode } from './html';
import { Doc, TEMPLATE_NAME } from './model';
import { DETAIL_META } from './details';
import { AREA_NAME, parseNoteAreas, COUNTER_STYLES, MARGIN_BOXES, PAGE_SIZES, pagePseudo, parseClip, parseLineNumbers, parsePageSide, parseContent, parseStringSet, parseField } from './page';
import { decorate, figuresOf, joinsOf, marksOf, setsOf, shadowOf, strokeOf, type Decorating } from './letters';
import { answered, themeOf, type Theme } from './theme';
import { angle, BORDER_STYLES, borderWidth, expand, insetTop, isOpacity, mirrored, parseHanging, tableFit, parseHangingPart, placeAt, polygon, shared, toneOf, viewBox, type Element } from './style';
import { parseColumnWidths, parseCounters, parseMarker, parseTabStops } from './tabs';
import { optionsIn } from './forms';
import { structureOf, PART } from './structure';
import { elementsOf, EVERYWHERE, FEATURES, grammar, holdersOf, tableOf, type Test, type Types } from './features';

export interface CheckOptions {
  /** What a font file covers and whether it may be embedded (this package does not read fonts). Without it, a face covers its unicode-range. */
  font?(f: EmbeddedFont): { covers(cp: number): boolean; /** `unsure`: its file does not say, or contradicts itself, which is no permission. */ embeddable: boolean; unsure?: boolean };
  /** Hold it to what a sealed file is: every character that is drawn is in a font of the file. A file with no font at all is good, and not sealed. */
  sealed?: boolean;
  /** The name of the file, to hold that too. */
  name?: string;
  /** Hold it to what a PageHTML file is, and not only its content: a renderer is embedded in it (renderer-required). */
  whole?: boolean;
}

/** One thing that is not as the standard says. */
export interface Finding {
  /** The rule, by its id. */
  rule: string;
  /** The module whose rule it is; none: of the core. */
  module?: string;
  /** A rule that is broken, or a recommendation that is not followed. */
  level: Level;
  /** What was found, in words of the check. */
  what: string;
  /** Where in the source, from 1, and as a number of characters before it. */
  line: number;
  column: number;
  offset: number;
  /** How many there are at this place. */
  count: number;
}
/** The edition of the standard that is checked. */
export const EDITION: number = FEATURES.edition;
/** What a check comes to. `untested`: the rules of the core for a writer that it cannot hold a file against. */
export interface Inspection { findings: Finding[]; untested: string[] }

type Loc = { startOffset: number; endOffset: number };
type Placed = HtmlNode & { sourceCodeLocation?: (Loc & { startTag?: Loc; endTag?: Loc; attrs?: Record<string, Loc> }) | null };
/** End tags that HTML lets a writer leave out, and elements that have none. */
const FILE_DETAILS = new Set<string>(Object.values(DETAIL_META));
const NO_END = new Set('html head body li p dt dd rt rp optgroup option colgroup caption thead tbody tfoot tr td th area base br col embed hr img input link meta source track wbr'.split(' '));

const NUM = String.raw`[+-]?(?:\d+\.?\d*|\.\d+)`;
const UNIT = '(?:px|pt|pc|mm|cm|in|q|em|rem)';
const re = (s: string): Test => { const r = new RegExp(`^(?:${s})$`, 'i'); return (v) => r.test(v); };
const word = (...ws: string[]): Test => { const s = new Set(ws); return (v) => s.has(v); };
const any = (...ts: Test[]): Test => (v) => ts.some((t) => t(v));
const notNegative = (t: Test): Test => (v) => !v.startsWith('-') && t(v);

const LENGTH = re(`[+-]?0+|${NUM}${UNIT}`);
const PCT = re(`${NUM}%`);
const POSITIVE = re('[1-9]\\d*');
const INTEGER = re('-?\\d+');
const NAMED = new Set([...COLOR_NAMES.keys(), 'transparent', 'currentcolor']);
const COLOR: Test = any((v) => NAMED.has(v.toLowerCase()), re('#(?:[0-9a-f]{3,4}|[0-9a-f]{6}|[0-9a-f]{8})'), re(String.raw`(?:rgb|hsl)a?\([\d\s.,%/a-z+-]+\)`), re(String.raw`var\(--[\w-]+,#[\da-f]{6}\)`));
const FAMILIES: Test = (v) => splitCss(v, ',').every((f) => /^\s*("(?:[^"\\]|\\[^])+"|'(?:[^'\\]|\\[^])+'|[^"'(){};]+)\s*$/.test(f) && !!f.trim());
const STRING = re(String.raw`"(?:[^"\\]|\\[^])*"|'(?:[^'\\]|\\[^])*'`);

/** A line of text: what the reader takes (letters.ts), its color one the format has. */
const LINES = (property: string): Test => (v) => { const d: Decorating = { line: [] }; return decorate(d, property, v, (t) => (LENGTH(t) || PCT(t) ? 1 : null)) && (d.color === undefined || COLOR(d.color)); };
/** A length as a number, for the readers that only ask whether it is one. */
const some = (t: string) => (LENGTH(t) ? 1 : null);
const said = (read: (v: string, bad: () => void) => unknown): Test => (v) => { let ok = true; read(v, () => { ok = false; }); return ok; };
const ranged = (t: Test): Types[string] => (v, r) => t(v) && (!r || (r[0] === 0 ? !v.startsWith('-') : parseFloat(v) >= r[0]) && parseFloat(v) <= r[1]);
const above0 = (t: Test): Test => (v) => t(v) && parseFloat(v) > 0;
const LINE_WIDTH = any(word('thin', 'medium', 'thick'), notNegative(LENGTH));

/** What each type of the registry (features.json, `types`) holds. */
export const TYPES: Types = {
  length: ranged(LENGTH), percentage: ranged(PCT), number: ranged(re(NUM)), integer: (v, r) => (r ? POSITIVE : INTEGER)(v), count: (v, r) => /^\d+$/.test(v) && (!r || +v >= r[0]), pixels: (v) => /^\d+(\.\d+)?$/.test(v),
  color: COLOR, string: STRING, 'string-list': (v) => optionsIn(v) !== undefined, name: (v) => /^[A-Za-z_][\w-]*$/.test(v), families: FAMILIES, hundreds: re('[1-9]00'),
  'positive-length': above0(LENGTH), 'positive-number': above0(re(NUM)), 'positive-percentage': (v) => /^\d*\.?\d+%$/.test(v) && parseFloat(v) > 0, 'shrink-share': (v) => /^\d+(\.\d+)?%$/.test(v) && parseFloat(v) > 0 && parseFloat(v) <= 100,
  'fit-share': (v) => /^(1|0?\.\d+)$/.test(v) && +v > 0,
  share: isOpacity, link: (v) => !/^(javascript|vbscript|data):/i.test(addressOf(v)),
  ligatures: (v) => joinsOf(v) !== null, figures: (v) => figuresOf(v) !== null, 'stylistic-sets': (v) => setsOf(v) !== null,
  decoration: LINES('text-decoration'), 'decoration-line': LINES('text-decoration-line'), 'decoration-style': LINES('text-decoration-style'), 'decoration-thickness': LINES('text-decoration-thickness'), 'decoration-skip': LINES('text-decoration-skip-spaces'),
  'line-style': (v) => BORDER_STYLES.has(v), 'counter-style': (v) => COUNTER_STYLES.has(v),
  'min-of-both': (v) => { const m = v.match(/^min\(\s*([^,]+?)\s*,\s*([^,]+?)\s*\)$/); return !!m && LENGTH(m[1]) && PCT(m[2]); },
  'share-and-length': (v) => shared(v, some) !== null, 'text-field': (v) => parseField(v, '#x') !== null, 'named-strings': said((v, bad) => parseStringSet(v, bad)), running: re('running\\(\\s*[A-Za-z_][\\w-]*\\s*\\)'),
  polygon: (v) => polygon(v, (x) => (/^-?0(px)?$/.test(x) ? 0 : some(x))) !== null, inset: (v) => insetTop(v, (x) => (/^0(px)?$/.test(x) ? 0 : notNegative(LENGTH)(x) ? 1 : null)) !== null, angle: (v) => angle(v) !== null,
  counters: (v) => parseCounters(v, 0) !== null, 'counters-set': (v) => parseCounters(v, 0)?.every((c) => c.name !== 'page' || c.n > 0) ?? false,
  'tab-stops': (v) => !!parseTabStops(v), 'column-widths': (v) => parseColumnWidths(v) !== undefined, 'place-x': (v) => !!placeAt(v, true, some), 'place-y': (v) => !!placeAt(v, false, some), 'table-fit': (v) => tableFit(v) !== null,
  autospace: word('normal', 'no-autospace', 'ideograph-alpha', 'ideograph-numeric', 'ideograph-alpha ideograph-numeric', 'ideograph-numeric ideograph-alpha'), hanging: (v) => parseHanging(v) !== undefined,
  'emphasis-marks': (v) => marksOf(v) !== null, 'emphasis-position': re('(over|under)( right)?|right (over|under)'), 'view-box': (v) => !!viewBox(v, some), ratio: notNegative(re(String.raw`${NUM}(?:\s*/\s*${NUM})?`)), mirror: (v) => mirrored(v) !== null, tone: (v) => toneOf(v) !== undefined,
  shadows: (v) => shadowOf(v, some) !== null && (v === 'none' || v.split(/,(?![^(]*\))/).every((s) => splitSpaces(s).every((t) => LENGTH(t) || COLOR(t)))),
  stroke: (v) => strokeOf(v, some) !== null && splitSpaces(v).length <= 2 && splitSpaces(v).every((t) => LENGTH(t) || COLOR(t)),
  outline: (v) => { const p = splitSpaces(v); return p.length <= 3 && p.every((t) => BORDER_STYLES.has(t) || LINE_WIDTH(t) || COLOR(t)); },
  'opening-word': (v) => /^([2-9]|[1-9]\d)(\s+\S+)?$/.test(v) && splitSpaces(v).slice(1).every(notNegative(LENGTH)),
  'area-name': (v) => AREA_NAME.test(v.toLowerCase()) && !/^none$/i.test(v), 'note-areas': (v) => parseNoteAreas(v) !== undefined, 'line-numbers': (v) => parseLineNumbers(v) !== undefined, 'page-side': (v) => parsePageSide(v) !== undefined,
  'page-size': (v) => { const p = v.toLowerCase().split(/\s+/); return p[0] in PAGE_SIZES ? p.length === 1 || (p.length === 2 && /^(portrait|landscape)$/.test(p[1])) : p.length <= 2 && p.every(notNegative(LENGTH)); },
  'marker-content': (v) => parseMarker(v) !== null, 'margin-content': said((v, bad) => parseContent(v, false, bad)),
  'notes-content': (v) => { let ok = true; const parts = parseContent(v, false, () => { ok = false; }); return ok && !!parts?.every((p) => 'text' in p || 'element' in p); }, clip: (v) => parseClip(v) !== undefined,
  'embedded-font': (v) => /^url\(/.test(v) && [...v.matchAll(/url\((["']?)([^)"']+)\1\)/g)].every((m) => /^data:/i.test(m[2])) && !/\blocal\(/.test(v), 'unicode-ranges': (v) => ranges(v).length === v.split(',').length,
};

const PROPERTIES = tableOf('element', TYPES);
/** A `::marker`, a page, a margin box in it, the area of the notes, and a font. */
const MARKER = tableOf('marker', TYPES), PAGE = tableOf('page', TYPES), BOX = tableOf('margin-box', TYPES), NOTES = tableOf('footnote', TYPES), FACE = tableOf('font-face', TYPES);
/** The elements of the format, with the attributes of their own. */
const BODY = elementsOf('body'), HEAD = elementsOf('head');
/** What may hold the text of a paragraph, and so its lasting id; and what may say how it looked. */
const HOLDS = holdersOf('data-pagehtml-block'), LOOKED = holdersOf('data-pagehtml-was'), CHANGED = holdersOf('data-pagehtml-change');
const VALUES: Record<string, Test> = Object.fromEntries(FEATURES.attributes.flatMap((a) => (a.values ? [[a.name, grammar(a.values, TYPES)]] : [])));
/** What a body outside the format adds, under a name of its own: kept, and never a fault. */
const EXTENSION = /^--x-[a-z][a-z0-9]*-[a-z][a-z0-9-]*$/, EXTENSION_ATTR = /^data-x-[a-z][a-z0-9]*-[a-z][a-z0-9-]*$/;
const CELLS = new Set(['td', 'th']), GROUPS = new Set(['tr', 'thead', 'tbody', 'tfoot']);

const AROUND = new Set(['p', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'div', 'ul', 'ol', 'li', 'table', 'tr', 'td', 'th', 'aside', 'section', 'figure', 'blockquote', 'article', 'header', 'footer', 'main', 'nav']);
const IN_COMMENT = new Set(['p', 'ul', 'ol', 'li', 'br', 'b', 'strong', 'i', 'em', 'u', 'a']);
/** A day, or a day and a time, as HTML writes them. */
const MOMENT = /^\d{4}-\d\d-\d\d([T ]\d\d:\d\d(:\d\d(\.\d+)?)?(Z|[+-]\d\d:?\d\d)?)?$/;
/** A day there is: no 31st of February. */
const isDay = (v: string) => { const d = new Date(`${v}T00:00:00Z`); return !Number.isNaN(+d) && d.toISOString().slice(0, 10) === v; };
/** The paragraph a node is in, or is. */
const blockOf = (n: HtmlNode): HtmlNode | undefined => { for (let x: HtmlNode | undefined = n; x; x = (x as { parentNode?: HtmlNode }).parentNode) if (x.tagName && TEXT_BLOCKS.has(x.tagName)) return x; return undefined; };
/** A field is one stretch of text in one paragraph: its parts follow each other, with nothing between them. */
function fieldsTwice(top: HtmlNode, tell: (n: HtmlNode) => void) {
  const done = new Set<string>(); let last: string | undefined;
  const go = (n: HtmlNode) => {
    if (n.nodeName === '#text') { if (n.value) last = undefined; return; }
    const name = n.attrs?.find((a) => a.name === 'data-pagehtml-field')?.value;
    if (name) { if (name !== last && done.has(name)) tell(n); done.add(name); last = name; return; }
    if (n.tagName && (AROUND.has(n.tagName) || n.tagName === 'img')) last = undefined;
    for (const c of n.childNodes ?? []) go(c);
  };
  go(top);
}

/** Hold a file against the format: the rules it breaks and how many times. Empty: the file is in it. Where each is, and what is only recommended: `inspect`. */
export function check(html: string, o: CheckOptions = {}): Map<string, number> {
  const report = new Map<string, number>();
  for (const f of inspect(html, o).findings) if (f.level === 'error') report.set(f.what, (report.get(f.what) ?? 0) + f.count);
  return report;
}

/** Hold a file against the format, and say of each thing found which rule it is of and where it stands. */
export function inspect(html: string, o: CheckOptions = {}): Inspection {
  const found: { what: string; at: number; count: number }[] = [];
  /** Where the check is now. */
  let here = 0;
  const bump = (what: string, count = 1, at = here) => { found.push({ what, at, count }); };
  // What parsing repairs is seen in the source alone (check-report).
  const doc = parse(html, { sourceCodeLocationInfo: true, onParseError: (e) => { if (e.code !== 'missing-doctype' && e.code !== 'non-conforming-doctype') bump(`HTML: ${e.code}`, 1, e.code === 'duplicate-attribute' ? 1 + Math.max(...[' ', '\n', '\t'].map((s) => html.lastIndexOf(s, e.startOffset))) : e.startOffset); } }) as unknown as HtmlNode & { mode?: string };
  const placeOf = (n: unknown): number | undefined => { for (let x = n as Placed | null | undefined; x; x = x.parentNode as Placed | undefined) if (x.sourceCodeLocation) return x.sourceCodeLocation.startOffset; return undefined; };
  const attrPlace = (n: unknown, name: string) => (n as Placed).sourceCodeLocation?.attrs?.[name]?.startOffset ?? placeOf(n) ?? 0;
  /** Where the value of an attribute starts, when it is written as it reads. */
  const valuePlace = (n: unknown, name: string, value: string) => { const a = attrPlace(n, name), v = html.indexOf(value, a), end = (n as Placed).sourceCodeLocation?.attrs?.[name]?.endOffset ?? a; return v >= 0 && v < end ? v : undefined; };
  if (doc.mode !== 'no-quirks') bump('no <!DOCTYPE html>');
  // The editions it says and the part of its renderer (structure.ts). The pieces are no content.
  const details = new Set<string>();
  let reviews = 0;
  const its = structureOf(doc), aside = new Set<unknown>(its.nodes);
  for (const f of its.editionFaults) bump(f, 1, placeOf(its.declared.find((n) => !its.inHead.includes(n)) ?? its.declared[1] ?? its.declared[0]) ?? 0);
  for (const f of its.partFaults) bump(`part: ${f}`, 1, placeOf((/^\d+ parts/.test(f) ? [...its.nodes, ...its.opened][1] : undefined) ?? its.opened[0] ?? its.nodes[0]) ?? 0);
  const scripts = its.nodes.flatMap((n) => (n.tagName === 'script' ? [] : (n.childNodes ?? []).filter((c) => c.tagName === 'script')));
  for (const n of scripts) {
    const a = (name: string) => n.attrs?.find((x) => x.name === name)?.value, runs = /^$|javascript|^module$/i.test(a('type') ?? '');
    const out = runs && /\b(fetch|importScripts|import)\s*\(\s*(?!["'`]data:)|\b(XMLHttpRequest|WebSocket|EventSource|localStorage|sessionStorage|indexedDB|sendBeacon|serviceWorker)\b/.exec((n.childNodes ?? []).map((c) => c.value ?? '').join(''));
    if (a('src') !== undefined) bump('a script of the part that is not in the file', 1, attrPlace(n, 'src'));
    else if (out) bump(`a script of the part that asks for ${out[1] ?? out[2]}`, 1, placeOf(n));
  }
  // A part that is damaged is told above. One that holds only data, such as checkpoints, shows nothing.
  const program = scripts.some((n) => /^$|javascript|^module$/i.test(n.attrs?.find((x) => x.name === 'type')?.value ?? '') && (n.childNodes ?? []).some((c) => c.value?.trim()));
  if (o.whole && !its.opened.length && !program) { const end = html.search(/<\/body\s*>(?![\s\S]*<\/body\s*>)/i); bump('no renderer in the file: it is PageHTML content, and not yet a PageHTML file', 1, end < 0 ? html.length : end); }
  if (its.edition !== undefined && its.edition > PROFILE_VERSION) bump(`edition ${its.edition} (this is ${PROFILE_VERSION})`, 1, placeOf(its.inHead[0]));
  if (html.includes('\ufffd')) bump('not UTF-8', 1, html.indexOf('\ufffd'));
  const top = (doc.childNodes ?? []).find((n) => n.tagName === 'html')!;

  // What is written: declarations.
  const declarations = (ds: Declaration[], table: Record<string, Test>, where = '', at?: (d: Declaration) => number | undefined) => {
    for (const written of ds) {
      here = at?.(written) ?? here;
      // A name of the theme stands for a color, or for a chain of fonts.
      const d = answered(written, theme);
      if (!d) { bump(`${where}${written.property}: ${written.value}, which :root does not name`); continue; }
      // A shorthand is what it stands for, in either direction.
      const parts = expand(d, 'ltr');
      if (/^(margin|padding|border-(width|style|color))$/.test(d.property) && splitSpaces(d.value).length > 4) { bump(`${where}${d.property}: ${d.value}`); continue; }
      for (const p of parts) {
        const known = Object.hasOwn(table, p.property) ? table[p.property] : undefined;
        if (!known) { if (!EXTENSION.test(d.property)) bump(`${where}property ${d.property}`); break; }
        const v = p.value.trim();
        // What `font` leaves out is as at first; where that is what the text comes to, it is told below.
        if (d.property === 'font' && p.property === 'line-height' && v === 'normal') continue;
        if (v !== 'inherit' && !known(v)) { bump(`${d.property.startsWith('--') ? '' : where}${d.property}: ${d.value.length > 60 ? `${d.value.slice(0, 60)}…` : d.value}`); break; }
      }
    }
  };
  let theme: Theme = themeOf([]);
  /** The boxes of a page that hold something, with what is said of them. */
  const boxes: [string, Declaration[], number][] = [];
  const pageRules: { pseudo: string; at: number; margins: boolean }[] = [];
  /** Where a margin box, and the size of a page of some kind, are written. */
  const inRule = new Map<string, number>();
  const faceAt = new Map<string, number>();
  const sheet = (css: string, from: number) => {
    const places: Places = { of: new Map(), out: [] }, s = parseStylesheet(css, places), of = (x: object) => from + (places.of.get(x) ?? 0);
    for (const [k, at] of places.out) bump(k, 1, from + at);
    for (const r of s.rules) {
      if (r.selectors.some((x) => x.marker)) declarations(r.declarations, MARKER, '::marker ', of);
      if (r.selectors.some((x) => !x.marker)) declarations(r.declarations, PROPERTIES, '', of);
      for (const d of r.declarations) if (d.property === '--pagehtml-index-order' && !r.declarations.some((x) => x.property === '--pagehtml-style-name' && /^index 1$/i.test(unquote(x.value.trim())))) bump('--pagehtml-index-order out of the style Index 1', 1, of(d));
    }
    for (const p of s.pages) {
      for (const b of p.boxes) inRule.set(`@page @${b.name} (not in the format)`, of(b));
      for (const d of p.declarations) if (d.property === 'size') inRule.set(`size in @page ${p.pseudo.trim()}`, of(d)); else if (d.property === '--pagehtml-note-areas' && /margin\(/i.test(d.value)) inRule.set('notes in a margin narrower than they are', of(d));
      pageRules.push({ pseudo: p.pseudo, at: of(p), margins: p.declarations.some((d) => /^margin/.test(d.property)) });
      const sel = pagePseudo(p.pseudo);
      // The rest of a page's rules are the reader's to report: it reads all of them.
      declarations(sel && (sel.first || sel.side || sel.name || sel.blank) ? p.declarations.filter((d) => d.property !== 'size' && d.property !== 'bleed') : p.declarations, PAGE, '@page ', of);
      for (const b of p.boxes) if (/^footnote\b/.test(b.name)) declarations(b.declarations, NOTES, '@footnote ', of);
      else if ((MARGIN_BOXES as readonly string[]).includes(b.name)) declarations(b.declarations, BOX, `@${b.name} `, of);
      for (const b of p.boxes) if (b.declarations.some((d) => d.property === 'content' && !/^(none|normal)$/i.test(d.value.trim()))) boxes.push([b.name, [...p.declarations, ...b.declarations], of(b.declarations[0])]);
    }
    for (const f of s.fontFaces) {
      here = of(f);
      const family = unquote((f['font-family'] ?? '').trim()).toLowerCase();
      if (!faceAt.has(family)) faceAt.set(family, here);
      if (!f['font-family'] || !f.src) bump('@font-face without a family or a src');
      if (f.src && !FACE.src(f.src)) bump('font from outside the file');
      // An OpenType font with no wrapping (`OTTO`, whatever it is called) is not one of the three kinds a file holds.
      if (f.src && /url\((["']?)data:(?:font\/otf|[^,]*,\s*T1RUT)/i.test(f.src)) bump('font that is not WOFF2, WOFF or TrueType');
      for (const [property, value] of Object.entries(f)) if (property !== 'src') declarations([{ property, value, important: false }], FACE, '@font-face ');
    }
  };

  // Elements and attributes.
  const attr = (n: HtmlNode, name: string) => n.attrs?.find((a) => a.name === name)?.value;
  let citeStyle: string | undefined;
  const wordsIn = (n: HtmlNode): string => (n.nodeName === '#text' ? n.value ?? '' : (n.childNodes ?? []).map(wordsIn).join(''));
  /** What a comment may have in it. */
  const said = (n: HtmlNode, tell: (what: string, count: number, at?: number) => void) => { if (!n.tagName || isComment(n)) return; if (!IN_COMMENT.has(n.tagName)) { tell(`comment with ${n.tagName} in it`, 1, placeOf(n)); return; } for (const c of n.childNodes ?? []) said(c, tell); };
  const ids = new Set<string>(), spreads = new Map<string, HtmlNode[]>();
  const links: { n: HtmlNode; to: string }[] = [], notes = new Map<string, HtmlNode>();
  const inline = new Map<string, (number | undefined)[]>();
  const inlineAt = (text: string, at: number | undefined) => { (inline.get(text) ?? inline.set(text, []).get(text)!).push(at); };
  let charset = false, title = false;
  const css: string[] = [], cssAt: number[] = [];
  /** The last place in the source the walk came by: what stands before it was moved there by the parser. */
  let past = -1;
  // A part that has something of the document in it is told of once, and not for its script and its attributes too.
  const opened = new Set<unknown>(its.opened);
  const walk = (n: HtmlNode, inBody: boolean) => {
    const tag = n.tagName, loc = (n as Placed).sourceCodeLocation;
    if (loc) {
      here = loc.startOffset;
      if (here < past && !(n.nodeName === '#text' && !/\S/.test(n.value ?? ''))) bump(`HTML: ${tag ?? 'text'} where it may not stand`);
      else past = Math.max(past, here);
      // Letters from two places in one text: the parser took them out of a table.
      if (n.nodeName === '#text' && inBody && /\S/.test(n.value ?? '') && /<[a-z/]/i.test(html.slice(here, loc.endOffset).replace(/<\/(body|html)\s*>/gi, ''))) bump('HTML: text where it may not stand', 1, here + html.slice(here, loc.endOffset).lastIndexOf('>') + 1);
      if (inBody && tag && !NO_END.has(tag) && loc.startTag && !loc.endTag && !EMPTY_TAG.test(html.slice(loc.startTag.startOffset, loc.startTag.endOffset))) bump(`HTML: ${tag} with no end tag`);
    }
    if (tag && tag !== 'html') {
      const table = inBody ? BODY : HEAD;
      if (aside.has(n)) return;
      if (tag === 'script') { if (!opened.has((n as Placed).parentNode)) bump('script'); }
      else if (!Object.hasOwn(table, tag)) { if (!(!inBody && tag === 'body')) bump(`element ${tag}${!inBody || Object.hasOwn(HEAD, tag) ? ` in ${inBody ? 'body' : 'head'}` : ''}`); }
    }
    if (tag) for (const a of n.attrs ?? []) {
      here = attrPlace(n, a.name);
      const own = tag === 'html' || inBody ? [...EVERYWHERE, ...(Object.hasOwn(BODY, tag) ? BODY[tag] : [])] : Object.hasOwn(HEAD, tag) ? HEAD[tag] : undefined;
      // Told of below: it is of the one part, or of the comments.
      if (inBody && (a.name === 'hidden' || (a.name === PART && opened.has(n)))) continue;
      if (own && a.name === BLOCK_ID && inBody && HOLDS.has(tag)) { if (blockIdOf(a.value) === undefined) bump(`${BLOCK_ID}="${a.value.slice(0, 40)}"`); }
      // What reviewers left: how it looked, and an end that was put in or taken out.
      else if (own && inBody && isWasAttr(a.name) && LOOKED.has(tag)) { if (a.name === 'data-pagehtml-was') { const said = parseDeclarations(a.value).filter((d) => d.value !== 'unset').map((d) => `${d.property}: ${d.value}`).join('; '); inlineAt(said, -here); } }
      else if (own && inBody && /^data-pagehtml-(author|time)$/.test(a.name) && n.attrs!.some((x) => isWasAttr(x.name))) { /* of the same change */ }
      else if (own && inBody && /^data-pagehtml-end(-author|-time)?$/.test(a.name) && HOLDS.has(tag)) { if (a.name === 'data-pagehtml-end' ? !/^(ins|del)$/.test(a.value) : attr(n, 'data-pagehtml-end') === undefined) bump(`${a.name}="${a.value.slice(0, 40)}"`); }
      else if (own && inBody && isMarkAttr(a.name) && CHANGED.has(tag)) { if (a.name === 'data-pagehtml-change' ? !/^(ins|del)$/.test(a.value) : attr(n, 'data-pagehtml-change') === undefined) bump(`${a.name}="${a.value.slice(0, 40)}"`); }
      else if (own && inBody && EXTENSION_ATTR.test(a.name)) { /* an extension's own */ }
      else if (own && !own.includes(a.name)) bump(/^on/.test(a.name) ? `script in ${a.name}` : `attribute ${a.name} on ${tag}`);
      else if (own && Object.hasOwn(VALUES, a.name) && !VALUES[a.name](a.value)) bump(`${a.name}="${a.value.slice(0, 40)}"`);
      if (a.name === 'style') inlineAt(a.value, valuePlace(n, 'style', a.value) ?? -here);
      if (a.name === 'datetime' && !(tag === 'time' ? /^\d{4}-\d\d-\d\d$/ : MOMENT).test(a.value) || a.name === 'datetime' && !isDay(a.value.slice(0, 10))) bump(`datetime="${a.value.slice(0, 40)}" on ${tag}`);
      if (/^data-pagehtml-((end|change)-)?time$/.test(a.name) && a.value && !MOMENT.test(a.value)) bump(`${a.name}="${a.value.slice(0, 40)}"`);
      if (a.name === 'id') { if (!a.value || /\s/.test(a.value)) bump('id that is empty or has a space'); else if (ids.has(a.value)) bump('id used twice'); ids.add(a.value); }
    }
    here = placeOf(n) ?? here;
    if (tag === 'math') { readMath(n as MathNode, (what) => bump(`${what} in an equation (not in the format)`)); return; }
    const role = attr(n, 'role');
    if (role !== undefined && ((tag === 'aside' && role !== 'doc-footnote') || (tag === 'section' && role !== 'doc-endnotes') || (tag === 'div' && role !== 'comment') || (tag === 'a' && role !== 'doc-noteref') || (tag === 'span' && !/^(checkbox|textbox|combobox)$/.test(role)))) bump(`role="${role}" on ${tag}`, 1, attrPlace(n, 'role'));
    if ((role === 'textbox' || role === 'combobox') && !attr(n, 'data-pagehtml-field')) bump('field without data-pagehtml-field');
    if (attr(n, 'data-pagehtml-field') !== undefined && role !== 'textbox' && role !== 'combobox') bump('field without a role');
    if (role === 'combobox' && attr(n, 'data-pagehtml-field-options') === undefined) bump('field that is a list without data-pagehtml-field-options');
    if (tag === 'time' && attr(n, 'datetime') === undefined) bump('time without datetime');
    if ((tag === 'ins' || tag === 'del') && (n.childNodes ?? []).some((c) => c.tagName && AROUND.has(c.tagName))) bump(`${tag} around blocks`);
    if (tag === 'span') {
      const signs = attr(n, 'data-pagehtml-checkbox-signs'), path = attr(n, 'data-pagehtml-index');
      if (signs !== undefined && [...signs].length !== 2) bump('checkbox with signs that are not two');
      if (role === 'checkbox' && [...wordsIn(n)].length !== 1) bump('checkbox whose text is not one sign');
      if (path && (path.match(/(?:\\.|[^:\\])+/gs) ?? []).length > 9) bump('data-pagehtml-index with more than nine levels');
      const cite = attr(n, 'data-pagehtml-cite'), style = attr(n, 'data-pagehtml-cite-style'), file = attr(n, 'data-pagehtml-file');
      if (cite !== undefined && !readCite(cite)) bump('data-pagehtml-cite that is not a citation');
      if (cite !== undefined && isCiteStyle(style)) { if (citeStyle !== undefined && citeStyle !== style) bump('data-pagehtml-cite-style that is not the one before it'); citeStyle ??= style; }
      if (style !== undefined && (cite === undefined || !isCiteStyle(style))) bump(`data-pagehtml-cite-style="${style.slice(0, 40)}"`);
      if (file !== undefined && file !== 'name' && file !== 'full') bump(`data-pagehtml-file="${file.slice(0, 40)}"`);
      for (const [a, of] of [['data-pagehtml-index-see', 'data-pagehtml-index'], ['data-pagehtml-formula-format', 'data-pagehtml-formula']]) if (attr(n, a) !== undefined && attr(n, of) === undefined) bump(`${a} without ${of}`);
      for (const a of ['data-pagehtml-index', 'data-pagehtml-formula', 'data-pagehtml-merge']) if (attr(n, a) !== undefined && !attr(n, a)!.trim()) bump(`${a} that says nothing`);
    }
    if (tag === 'ruby') {
      const kids = n.childNodes ?? [], rt = kids.filter((x) => x.tagName === 'rt');
      if (rt.length !== 1 || kids[kids.length - 1] !== rt[0] || kids.length < 2 || rt[0].childNodes?.some((x) => x.tagName)) bump('ruby that is not text and one rt after it');
    }
    if (tag === 'rt' && (n as { parentNode?: HtmlNode }).parentNode?.tagName !== 'ruby') bump('rt out of a ruby');
    if (role === 'checkbox' && !/^(true|false)$/.test(attr(n, 'aria-checked') ?? '')) bump('checkbox without aria-checked');
    if (isNoteElement(n) && !attr(n, 'id')) bump(`${isEndnote(n) ? 'end' : 'foot'}note without an id`);
    if (isEndnotes(n) && (n.childNodes ?? []).filter((x) => x.tagName === 'ol').length !== 1) bump('endnotes that are not in one list');
    if (isReviewRegion(n)) {
      if (++reviews > 1) bump('comments in more than one place');
      if (attr(n, 'hidden') === undefined) bump('comments that are not hidden');
      const up = (n as { parentNode?: HtmlNode }).parentNode, beside = up?.childNodes ?? [];
      if (up?.tagName !== 'body' || beside.slice(beside.indexOf(n) + 1).some((x) => x.tagName && x.tagName !== 'script' && !aside.has(x) && !isReviewRegion(x))) bump('comments that are not at the end of the body');
      if ((n.childNodes ?? []).some((x) => (x.tagName ? !isComment(x) : x.nodeName === '#text' && /\S/.test(x.value ?? '')))) bump('something that is no comment among the comments');
    } else if (attr(n, 'hidden') !== undefined && !opened.has(n)) bump(`hidden on ${tag}`, 1, attrPlace(n, 'hidden'));
    if (isComment(n)) { const up = (n as { parentNode?: HtmlNode }).parentNode; if (isReviewRegion(up)) { if (!attr(n, 'id')) bump('comment without an id'); } else if (!isComment(up) || !isReviewRegion((up as { parentNode?: HtmlNode }).parentNode)) bump('comment out of the comments');
      for (const c of n.childNodes ?? []) said(c, bump); }
    if (tag === 'li' && !/^(ol|ul)$/.test((n as { parentNode?: HtmlNode }).parentNode?.tagName ?? '')) bump('li outside a list');
    if (tag === 'meta') {
      const name = attr(n, 'name');
      if (attr(n, 'charset') !== undefined) charset ||= /^utf-?8$/i.test(attr(n, 'charset')!.trim());
      else if (name === 'pagehtml-track') { if (!/^(on|off)$/i.test((attr(n, 'content') ?? '').trim())) bump('pagehtml-track that is neither on nor off'); }
      else if (name === 'pagehtml-template') { if (!TEMPLATE_NAME.test((attr(n, 'content') ?? '').trim())) bump('pagehtml-template that is not a name'); }
      else if (name !== undefined && FILE_DETAILS.has(name)) { if (details.has(name)) bump(`meta ${name} twice`); details.add(name); }
      else if (name !== undefined && !/^pagehtml$/i.test(name)) bump(`meta ${name}`);
    }
    if (tag === 'title') title ||= (n.childNodes ?? []).some((c) => /\S/.test(c.value ?? ''));
    if (tag === 'style') { css.push((n.childNodes ?? []).map((c) => c.value ?? '').join('')); cssAt.push(placeOf(n.childNodes?.[0] ?? n) ?? 0); }
    if (inBody) {
      const kids = n.childNodes ?? [], says = (x: HtmlNode): boolean => (x.nodeName === '#text' ? /\S/.test(x.value ?? '') : x.tagName === 'img' || (x.childNodes ?? []).some(says));
      if (attr(n, BLOCK_ID) !== undefined && tag !== 'tr' && kids.some((c) => c.tagName && TEXT_BLOCKS.has(c.tagName)) && !kids.some((c) => (c.nodeName === '#text' ? /\S/.test(c.value ?? '') : c.tagName && !TEXT_BLOCKS.has(c.tagName)))) bump(`${BLOCK_ID} on ${tag}, which holds blocks and no text`, 1, attrPlace(n, BLOCK_ID));
      if (tag === 'caption' && (n as { parentNode?: HtmlNode }).parentNode?.childNodes?.find((c) => c.tagName) !== n) bump('caption that is not the first in its table');
      if (tag === 'img' && attr(n, 'alt') === undefined) bump('img with no alt');
      if (tag === 'img' && attr(n, 'data-pagehtml-spread') !== undefined) { const of = attr(n, 'data-pagehtml-spread')!; spreads.set(of, [...(spreads.get(of) ?? []), n]); }
      if (tag === 'thead' && kids.some((r) => r.childNodes?.some((c) => c.tagName === 'td')) && !kids.some((r) => r.childNodes?.some((c) => c.tagName === 'th'))) bump('thead with td alone');
      const to = attr(n, 'href');
      if (tag === 'a' && to?.startsWith('#')) links.push({ n, to: to.slice(1) });
      if (tag === 'a' && role === 'doc-noteref' && !says(n)) bump('a call with no number or sign');
      if (tag === 'aside' && attr(n, 'id')) notes.set(attr(n, 'id')!, n);
    }
    for (const c of n.childNodes ?? []) walk(c, inBody || tag === 'body');
    if (tag === 'body' || inBody) return;
  };
  walk(top, false);
  here = placeOf(top) ?? 0;
  if (!attr(top, 'lang')?.trim()) bump('no lang on html');
  if (!charset) bump('no <meta charset="utf-8">');
  if (!title) bump('no title');
  if (o.name !== undefined && !/\.html$/i.test(o.name)) bump('file name that does not end in .html', 1, 0);
  // In the text and in the attributes: a file may tell of paths, and one in a comment or beside a picture is of whoever made it.
  const trace = /<!--(?:(?!-->)[^])*?(?:file:\/\/|[A-Z]:\\Users\\|\/Users\/|\/home\/)|\s(?:alt|title|class|id)="(?:file:\/\/|[A-Z]:\\Users\\|\/Users\/|\/home\/)/.exec(html);
  if (trace) bump('a path of a machine', 1, trace.index);
  theme = themeOf(css);
  for (const n of theme.bad) { const k = css.map((c) => c.includes(`${n}:`)).lastIndexOf(true); bump(`:root ${n}`, 1, k < 0 ? cssAt[0] : cssAt[k] + css[k].lastIndexOf(`${n}:`)); }
  css.forEach((c, k) => sheet(c, cssAt[k]));
  if (!/font-kerning\s*:/.test(css.join('')) && ![...inline.keys()].some((t) => /font-kerning\s*:/.test(t))) bump('no font-kerning', 1, cssAt[0] ?? 0);
  // Each text once, and what is found in it at every place it stands.
  for (const [text, at] of inline) {
    const places: Places = { of: new Map(), out: [] }, from = found.length;
    here = 0;
    declarations(parseDeclarations(text, places), PROPERTIES, '', (d) => places.of.get(d) ?? 0);
    const said = found.splice(from);
    for (const a of at) for (const f of said) found.push({ ...f, at: a === undefined ? 0 : a < 0 ? -a : a + f.at });
  }

  // What the document comes to.
  const r = readTree(top);
  const deadLinks: HtmlNode[] = [], blockIds = new Set<string>(), again: HtmlNode[] = [];
  const all = (n: HtmlNode) => { const v = n.attrs && blockIdOf(attr(n, BLOCK_ID) ?? ''); if (v !== undefined) { if (blockIds.has(String(v))) again.push(n); blockIds.add(String(v)); } for (const c of n.childNodes ?? []) all(c); };
  all(top);
  /** What only the whole of the document shows: where it stands. */
  const at = (k: string): unknown[] => {
    const within = (n: HtmlNode) => { for (let x = n.parentNode; x; x = x.parentNode) if (isNoteElement(x)) return true; return false; };
    if (k.startsWith(BLOCK_ID)) return again;
    if (k === 'comment on no text' || k === 'text that points at a missing comment') { const all: HtmlNode[] = [], see = (n: HtmlNode) => { if (n.tagName) all.push(n); for (const c of n.childNodes ?? []) see(c); }; see(top); const to = new Set(all.flatMap((n) => (attr(n, 'aria-details') ?? '').split(/\s+/))), notes = new Set(all.filter(isComment).map((n) => attr(n, 'id'))); return k === 'comment on no text' ? all.filter((n) => isComment(n) && attr(n, 'id') && !to.has(attr(n, 'id')!)) : all.filter((n) => (attr(n, 'aria-details') ?? '').split(/\s+/).some((id) => id && !notes.has(id))); }
    if (k === 'page reference to a missing target') return links.filter((l) => !ids.has(l.to) && attr(l.n, 'role') === undefined).map((l) => l.n);
    if (k === 'footnote call to a missing note') return links.filter((l) => !ids.has(l.to) || !notes.has(l.to)).filter((l) => attr(l.n, 'role') === 'doc-noteref').map((l) => l.n);
    if (k === 'footnote call inside a footnote') return links.filter((l) => notes.has(l.to) && within(l.n)).map((l) => l.n);
    if (k === 'footnote without a call') return [...notes].filter(([id]) => !links.some((l) => l.to === id && !within(l.n))).map(([, n]) => n);
    return [];
  };
  const inPages = (k: string) => { if (inRule.has(k)) return inRule.get(k)!; const e = /^element\([^)]*\)/.exec(k)?.[0], s = e === undefined ? -1 : css.findIndex((c) => c.includes(e)); if (s >= 0) return cssAt[s] + css[s].indexOf(e!); const p = /@page (\S.*?)(?: \(not|$)/.exec(k)?.[1]; return (p !== undefined ? pageRules.find((x) => x.pseudo === p) : /^pages of/.test(k) ? pageRules.find((x) => x.pseudo && x.margins) : undefined)?.at ?? pageRules[0]?.at ?? cssAt[0] ?? 0; };
  const told = new Set(found.map((f) => f.what));
  for (const [k, n] of r.tree.found ?? []) {
    // A value of a page rule: its declaration was told above, where it stands.
    if (/^@page |^--pagehtml-note-areas|^comments? |in an equation/.test(k) && told.has(k)) continue;
    const nodes = r.tree.foundAt?.get(k) ?? at(k);
    for (let i = 0; i < n; i++) bump(k, 1, nodes.length ? placeOf(nodes[Math.min(i, nodes.length - 1)]) : inPages(k));
  }
  // A link to nothing, but for calls and references, which are told above.
  for (const { n, to } of links) if (to && !ids.has(to) && attr(n, 'role') !== 'doc-noteref') deadLinks.push(n);
  const look = r.tree.look!;
  for (const all of spreads.values()) if (all.length !== 2) for (const n of all) bump('data-pagehtml-spread that is not on two images', 1, placeOf(n));
  const quotes = new Map<HtmlNode, HtmlNode[]>();
  const refs = new Set<unknown>(), textIn = (el: Element): string => el.children.map((x) => (typeof x === 'string' ? x : textIn(x))).join('');
  const tableSaid = /border-spacing|border-collapse|table-layout/.test(css.join('') + [...inline.keys()].join(''));
  const bidiSaid = (css.join('') + [...inline.keys()].join('')).includes('unicode-bidi');
  const visit = (el: Element, inBody: boolean, running = false) => {
    const c = look.computed(el), t = el.tag;
    here = placeOf(el.src) ?? here;
    if (c.display === 'none' || t === 'math') return;
    if (t === 'a' && el.attrs.href?.startsWith('#') && /^target-counter/.test(c.content)) { refs.add(el.src); if (!/\S/.test(textIn(el))) bump('a page reference with no text'); }
    if (t === 'a' && el.attrs.href?.startsWith('#') && /^target-text/.test(c.content)) { const n = el.src as HtmlNode, b = blockOf(n); if (b) quotes.set(b, [...(quotes.get(b) ?? []), n]); }
    if (t === 'a' && el.attrs.href?.startsWith('#') && notes.has(el.attrs.href.slice(1)) && el.attrs.role === undefined) bump('a call that does not say it is one');
    if (inBody && t !== 'table' && tableSaid) for (const d of look.cascade.declared(el)) if (/^(border-spacing|border-collapse|table-layout)$/.test(d.property) && !(d.property === 'table-layout' && c.tableLayout === 'fixed')) bump(`${d.property} on ${t}`);
    // Only a call of a note stands apart from the direction of the text around it.
    if (bidiSaid && !(t === 'a' && (el.attrs.role === 'doc-noteref' || notes.has(el.attrs.href?.slice(1) ?? ''))) && look.cascade.declared(el).some((d) => d.property === 'unicode-bidi')) bump(`unicode-bidi on ${t}`);
    const flow = c.display === 'block' || c.display === 'list-item';
    const over = (what: string) => bump(`${what} on ${t}`);
    const says = inBody ? el.children.filter((x) => typeof x === 'string').join('') : '';
    // Browsers have heights and tabs of their own where a file does not say.
    if (/\S/.test(says) && 'factor' in c.lineHeight && c.lineHeight.normal) bump('text with no line-height');
    if (says.includes('\t') && c.tabSize === null && c.whiteSpace !== 'normal') bump('a tab with no tab-size');
    if (inBody || t === 'body' || t === 'html') {
      const beside = flow && (c.float === 'left' || c.float === 'right');
      const on = flow && c.absolute;
      if (c.running && el.parent?.tag !== 'body') bump('position: running on what is no child of body');
      if (running && (c.columnCount ?? 1) > 1) bump('columns in a running element');
      if (running && [c.breakBefore, c.breakAfter].some((b) => /^(page|left|right|recto|verso)$/.test(b))) bump('a page break in a running element');
      if (t === 'table' && c.writingMode === 'vertical-rl') bump('writing-mode: vertical-rl on table');
      if (beside && !['table', 'div', 'aside', 'img'].includes(t)) over('float');
      if (c.absolute && !flow && t !== 'img' || on && t !== 'div') over('position: absolute');
      if (c.minHeight && !beside && !on) over('min-height');
      else if (c.alignContent === 'space-between' ? !((c.columnCount ?? 1) > 1) : c.alignContent !== 'start' && !beside && !on) over('align-content');
      if (c.width !== null && !beside && !on && !['img', 'table', 'col', 'colgroup', 'td', 'th'].includes(t)) over('width');
      const framed = (beside || on) && t !== 'table';
      if (c.height !== null && t !== 'img' && t !== 'tr' && !(framed && (c.clip || c.flow))) over('height');
      if (c.clip && (!framed || c.height === null)) over('overflow');
      if (c.maxWidth !== null && t !== 'img') over('max-width');
      if (c.maxHeight !== null && t !== 'img') over('max-height');
      if (c.aspectRatio !== null && t !== 'img') over('aspect-ratio');
      if (c.tableLayout === 'fixed' && t !== 'table') over('table-layout');
      if (c.noteRun && c.float !== 'footnote' && !(t === 'aside' && el.attrs.role === 'doc-footnote')) over('footnote-display');
      if (c.noteArea && c.float !== 'footnote' && !(t === 'aside' && el.attrs.role === 'doc-footnote')) over('--pagehtml-note-area');
      if (c.tableFit && t !== 'table') over('--pagehtml-table-fit');
      if (c.openTop && !(beside && t === 'div')) over('--pagehtml-opening-align');
      if (c.wrapBoth && c.float !== 'left' && c.float !== 'right') over('--pagehtml-wrap');
      if ((c.shapeTop || c.shapeSides) && c.float !== 'left' && c.float !== 'right') over('shape-outside');
      if (c.flow && (!framed || !c.absolute || c.height === null)) over('--pagehtml-flow');
      if (c.fade < 1 && t !== 'img') over('opacity');
      if (c.tone && t !== 'img') over('filter');
      if (c.shape && (t !== 'img' || (c.float !== 'left' && c.float !== 'right'))) over('shape-outside');
      if ((c.rotate || c.viewBox || c.scale[0] < 0 || c.scale[1] < 0) && t !== 'img' && !(on && !c.viewBox && c.scale[0] > 0 && c.scale[1] > 0)) over(c.rotate ? 'rotate' : c.viewBox ? 'object-view-box' : 'scale');
      if (!flow && t !== 'img' && (c.float === 'left' || c.float === 'right')) over('float');
      const box = t !== 'img' && !flow || t === 'table' || GROUPS.has(t) || t === 'html' || t === 'body';
      if (box && [c.borderTop, c.borderRight, c.borderBottom, c.borderLeft].some((b) => borderWidth(b) > 0) && !(t === 'table' && c.collapse)) over('border');
      if ((box && flow || t === 'img') && !/^transparent$/i.test(c.backgroundColor)) over('background-color');
      const v = c.verticalAlignRaw, cell = CELLS.has(t) || GROUPS.has(t);
      if (cell ? v === 'sub' || v === 'super' : /^(top|middle|bottom)$/.test(v)) over(`vertical-align: ${v}`);
      if (c.writingMode && c.writingMode !== 'horizontal-tb' && !CELLS.has(t) && t !== 'table') over('writing-mode');
      if (c.float === 'footnote' && (flow || t === 'img')) over('float: footnote');
    }
    for (const ch of el.children) if (typeof ch !== 'string') visit(ch, inBody || t === 'body', running || !!c.running);
  };
  visit(look.root, false);
  // A text that says itself, also by way of another.
  if (quotes.size) {
    const byId = new Map<string, HtmlNode>(), see = (n: HtmlNode) => { const id = attr(n, 'id'); if (id && !byId.has(id)) byId.set(id, n); for (const c of n.childNodes ?? []) see(c); };
    see(top);
    const to = (a: HtmlNode) => { const n = byId.get(attr(a, 'href')!.slice(1)); return n && blockOf(n); };
    for (const [b, all] of quotes) for (const a of all) {
      const seen = new Set<HtmlNode>(), next = [to(a)];
      for (let n = next.pop(); n; n = next.pop()) if (!seen.has(n)) { seen.add(n); for (const x of quotes.get(n) ?? []) next.push(to(x)); }
      if (seen.has(b)) bump('a reference to a text that holds it', 1, placeOf(a));
    }
  }
  for (const n of deadLinks) if (!refs.has(n)) bump('a link to nothing in the file', 1, placeOf(n));
  for (const [name, said, at] of boxes) { here = at; const c = look.cascade.computeDeclarations(said, look.computed(look.root)); if ('factor' in c.lineHeight && c.lineHeight.normal) bump(`@${name} with no line-height`); }

  // Fonts: every character is drawn by a font of the file, from the chain it asks for.
  const letterAt = (cps: number[]) => {
    const wanted = new Set(cps), stack: HtmlNode[] = [top];
    for (let n = stack.pop(); n; n = stack.pop()) {
      if (n.nodeName === '#text' && n.parentNode?.tagName !== 'style' && n.parentNode?.tagName !== 'title') { let i = placeOf(n) ?? 0; for (const c of n.value ?? '') { if (wanted.has(c.codePointAt(0)!)) return html.startsWith(c, i) ? i : placeOf(n); i += c.length; } }
      for (const c of [...(n.childNodes ?? [])].reverse()) stack.push(c);
    }
    // What is drawn and not written: the number of a list, or a margin box.
    const list = /<li[\s>]/i.exec(html.slice(placeOf(top) ?? 0));
    return list ? (placeOf(top) ?? 0) + list.index : pageRules[0]?.at ?? cssAt[0] ?? 0;
  };
  // A mark that no font has, where every letter it is on has the two of them as one character (font-precomposed).
  fieldsTwice(top, (n) => bump('field name that another field has', 1, placeOf(n)));
  let written: string | undefined;
  const wordsOf = (n: HtmlNode): string => (n.nodeName === '#text' ? n.value ?? '' : n.tagName === 'style' || n.tagName === 'script' ? '' : (n.childNodes ?? []).map(wordsOf).join(''));
  const composed = (cp: number, covers: (cp: number) => boolean) => {
    const c = String.fromCodePoint(cp); if (!/\p{M}/u.test(c)) return false;
    const all = [...(written ??= wordsOf(top)).matchAll(new RegExp(`.?${c}`, 'gsu'))];
    return all.length > 0 && all.every(([s]) => { const one = [...s.normalize('NFC')]; return one.length === 1 && one[0] !== c && covers(one[0].codePointAt(0)!); });
  };
  const fonts = embeddedFonts(css.join('\n'));
  const faces: AppFace[] = fonts.map((f) => ({ ...f, covers: () => true, embeddable: true, ...o.font?.(f) }));
  for (const f of faces) if (!f.embeddable) bump((f as { unsure?: boolean }).unsure ? `font ${f.family} does not say that it may be embedded` : `font ${f.family} may not be embedded`, 1, faceAt.get(f.family.toLowerCase()) ?? cssAt[0] ?? 0);
  for (const { style, chars } of usage(new Doc(r.blocks), r.page).values()) {
    const chain = style.fontFamily.filter((f) => !GENERIC.has(f.toLowerCase())).map((f) => pick(faces.filter((x) => x.family.toLowerCase() === f.toLowerCase()), style.fontWeight, style.fontStyle === 'italic'));
    // An equation takes its letters from any font of the file: from the one with the numbers of mathematics before the text's.
    if (style.key.endsWith('\u0000math')) chain.push(faces);
    const covers = (cp: number) => chain.some((fs) => fs.some((f) => inRange(ranges(f.unicodeRange), cp) && f.covers(cp)));
    const missing = [...chars].filter((cp) => !INVISIBLE(cp) && !covers(cp) && !composed(cp, covers));
    // A file with no font in it is a good file, and is not sealed: how its lines break is up to what the reader has.
    if (missing.length && (fonts.length || o.sealed)) bump(chain.some((fs) => fs.length) ? 'characters no font of their chain covers' : `text in ${style.fontFamily[0]}, with no font of its chain in the file`, missing.length, letterAt(missing));
  }
  // Lines and columns, counted once over the source.
  found.sort((a, b) => a.at - b.at);
  const findings: Finding[] = [];
  let line = 1, start = 0;
  for (const f of found) {
    for (let e = html.indexOf('\n', start); e >= 0 && e < f.at; e = html.indexOf('\n', start)) { line++; start = e + 1; }
    findings.push({ ...(f.what.startsWith('text in ') && !fonts.length ? { rule: 'font-sealed', level: 'error' as const } : ruleOf(f.what)), what: f.what, line, column: f.at - start + 1, offset: f.at, count: f.count });
  }
  return { findings, untested: [...UNTESTED, ...(o.font ? [] : ['font-permission']), ...(o.name === undefined ? ['file-name'] : []), ...(o.sealed ? [] : ['font-sealed']), ...(o.whole ? [] : ['renderer-required'])] };
}

/** A tag that ends itself, as in SVG and MathML. */
const EMPTY_TAG = /\/>$/;
/** What stands in the text as a block, or as a part of a table. */
const TEXT_BLOCKS = new Set('p h1 h2 h3 h4 h5 h6 div section article header footer main nav aside blockquote figure figcaption ol ul li dl dt dd table caption thead tbody tfoot tr td th'.split(' '));

/** Characters that draw nothing whatever the font: an image's place, joiners, marks of direction, the soft hyphen. */
const INVISIBLE = (cp: number) => cp === 0xfffc || cp === 0xad || cp === 0xfeff || (cp >= 0x200b && cp <= 0x200f) || (cp >= 0x202a && cp <= 0x202e) || (cp >= 0x2060 && cp <= 0x206f) || (cp >= 0xfe00 && cp <= 0xfe0f);
const splitSpaces = (v: string) => v.trim().split(/\s+(?![^(]*\))/);
