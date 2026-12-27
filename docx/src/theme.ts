// The theme of a Word file (word/theme/theme1.xml) and the theme of ours.
// In: a color Word takes from its theme is written, before anything reads the file, with its name
// after its digits ("4472C4_accent1_t99"), and `cssColor` makes of it a color of the document's
// theme. Out: the same the other way, once every part is made.
import { plainColor, realFonts, shadeIn, shadeOf, themeOf, type Theme as OurTheme } from '../../document/src/theme';
import { THEME_COLORS } from '../../document/src/theme-names';
import type { Zip } from './zip';

const attr = (t: string, name: string) => t.match(new RegExp(` w:${name}="([^"]*)"`))?.[1];
const MARKED = /^([\da-f]{6})_([A-Za-z]+\d?)(?:_([ts])([\da-f]{2}))?$/i;

/** A color of Word's as CSS: six digits, or one of the theme's, by its name. Undefined: `auto`, or none. */
export function cssColor(c: string | undefined): string | undefined {
  if (!c) return undefined;
  if (/^[\da-f]{6}$/i.test(c)) return `#${c.toLowerCase()}`;
  const m = MARKED.exec(c), of = m && THEME_COLORS.find((x) => x.uses === m[2] || x.word === m[2]);
  return of ? `var(${m![3] ? shadeOf(of.name, byOf(m![3], m![4])).name : of.name})` : undefined;
}
const byOf = (kind: string, hex: string) => { const k = parseInt(hex, 16) / 255; return kind.toLowerCase() === 't' ? 1 - k : k - 1; };

const SAME: Record<string, string> = { dark1: 'text1', light1: 'background1', dark2: 'text2', light2: 'background2' };

/** The parts of the file with the names of theme colors beside their digits; and what our theme has to say for them. */
export function markTheme(zip: Zip): { colors: Record<string, string> } {
  const xml = zip.text('word/theme/theme1.xml')?.match(/<a:clrScheme[ >][\s\S]*?<\/a:clrScheme>/)?.[0], colors: Record<string, string> = {};
  if (!xml) return { colors };
  const own = new Map(THEME_COLORS.flatMap((c) => { const v = xml.match(new RegExp(`<a:${c.word}>\\s*<a:(?:srgbClr val|sysClr [^>]*lastClr)="([\\da-fA-F]{6})"`))?.[1]; return v ? [[c.uses, { name: c.name, hex: v.toUpperCase() }] as const] : []; }));
  const used = new Set<string>();
  const say = (name: string | undefined, tint: string | undefined, shade: string | undefined): string | undefined => {
    const uses = SAME[name ?? ''] ?? name, c = own.get(uses ?? '');
    if (!c) return undefined;
    const full = (v: string | undefined) => v === undefined || /^ff$/i.test(v), turn = !full(tint) ? `_t${tint}` : !full(shade) ? `_s${shade}` : '';
    used.add(uses!);
    if (turn) { const s = shadeOf(c.name, byOf(turn[1], turn.slice(2))); colors[s.name] = s.css; }
    return `${c.hex}_${uses}${turn}`;
  };
  for (const n of zip.names.filter((x) => /^word\/[\w]+\.xml$/.test(x))) {
    const text = zip.text(n)!;
    if (!/ w:theme(?:Color|Fill)="/.test(text)) continue;
    zip.set(n, text.replace(/<w:[\w]+ [^>]*w:theme(?:Color|Fill)="[^>]*>/g, (t) => {
      const c = say(attr(t, 'themeColor'), attr(t, 'themeTint'), attr(t, 'themeShade')), f = say(attr(t, 'themeFill'), attr(t, 'themeFillTint'), attr(t, 'themeFillShade'));
      // The color of text is in `val`; of a line and of a pattern, in `color`.
      const at = /^<w:color /.test(t) ? 'val' : 'color';
      if (c) t = attr(t, at) === undefined ? t.replace(/(\/?>)$/, ` w:${at}="${c}"$1`) : t.replace(new RegExp(` w:${at}="[^"]*"`), ` w:${at}="${c}"`);
      if (f) t = attr(t, 'fill') === undefined ? t.replace(/(\/?>)$/, ` w:fill="${f}"$1`) : t.replace(/ w:fill="[^"]*"/, ` w:fill="${f}"`);
      return t;
    }));
  }
  if (!used.size) return { colors: {} };
  return { colors: { ...Object.fromEntries([...own.values()].map((c) => [c.name, `#${c.hex.toLowerCase()}`])), ...Object.fromEntries(Object.entries(colors).sort(([a], [b]) => (a < b ? -1 : 1))) } };
}

// ---- Out --------------------------------------------------------------------------------

const FONTS: Record<string, string> = { '--pagehtml-theme-heading-font': 'majorHAnsi', '--pagehtml-theme-body-font': 'minorHAnsi', '--pagehtml-theme-heading-font-complex': 'majorBidi', '--pagehtml-theme-body-font-complex': 'minorBidi' };
export const isThemeFont = (name: string | undefined): name is string => !!name && name in FONTS;

/** A color's digits, where Word has no place for its name. */
export const plainHex = (hex: string) => hex.replace(/~.*/, '');

/** Text of a part with `4472C4~--pagehtml-theme-accent-1` and `Calibri~--pagehtml-theme-body-font` in it, as Word says them. */
export function withTheme(xml: string, theme: OurTheme): string {
  if (!xml.includes('~--')) return xml;
  const two = (n: number) => Math.round(n * 255).toString(16).toUpperCase().padStart(2, '0');
  return xml.replace(/ w:(val|color|fill)="([\dA-Fa-f]{6})~(--[\w-]+)"/g, (_, at: string, hex: string, name: string) => {
    const { of, by } = shadeIn(name, theme), c = THEME_COLORS.find((x) => x.name === of), fill = at === 'fill';
    return ` w:${at}="${hex}"${c ? ` w:theme${fill ? 'Fill' : 'Color'}="${c.uses}"${by ? ` w:theme${fill ? 'Fill' : ''}${by > 0 ? 'Tint' : 'Shade'}="${two(1 - Math.abs(by))}"` : ''}` : ''}`;
  }).replace(/<w:rFonts [^>]*w:ascii="[^"~]*~(--[\w-]+)"[^>]*>/g, (_, name: string) => { const f = FONTS[name]; return `<w:rFonts w:asciiTheme="${f}" w:hAnsiTheme="${f}" w:eastAsiaTheme="${f}" w:cstheme="${f}"/>`; }).replace(/([\dA-Fa-f]{6})~--[\w-]+/g, '$1');
}

/** The theme's part. `wordName`: what Word calls the first font of a chain. */
export function themeXml(css: readonly string[], wordName: (chain: string[]) => string): string | undefined {
  const theme = themeOf(css);
  if (![...theme.colors.keys()].some((n) => THEME_COLORS.some((c) => c.name === n)) && ![...theme.fonts.keys()].some(isThemeFont)) return undefined;
  const esc = (t: string) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');
  const face = (name: string, or: string) => { const f = theme.fonts.get(name); return esc(f ? theme.fonts.get(`${name}-source`)?.[0] ?? wordName(realFonts(f)) : or); };
  const color = (c: (typeof THEME_COLORS)[number]) => `<a:${c.word}><a:srgbClr val="${(plainColor(theme.colors.get(c.name)?.hex ?? c.hex)).slice(1).toUpperCase()}"/></a:${c.word}>`;
  const fonts = (kind: 'major' | 'minor', ours: string) => { const cs = face(`${ours}-complex`, ''); return `<a:${kind}Font><a:latin typeface="${face(ours, kind === 'major' ? 'Calibri Light' : 'Calibri')}"/><a:ea typeface=""/><a:cs typeface="${cs}"/>${cs ? `<a:font script="Hebr" typeface="${cs}"/>` : ''}</a:${kind}Font>`; };
  const fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>', three = (x: string) => x.repeat(3), ln = (w: number) => `<a:ln w="${w}" cap="flat" cmpd="sng" algn="ctr">${fill}<a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>`;
  return `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme"><a:themeElements><a:clrScheme name="PageHTML">${THEME_COLORS.map(color).join('')}</a:clrScheme><a:fontScheme name="PageHTML">${fonts('major', '--pagehtml-theme-heading-font')}${fonts('minor', '--pagehtml-theme-body-font')}</a:fontScheme><a:fmtScheme name="Office"><a:fillStyleLst>${three(fill)}</a:fillStyleLst><a:lnStyleLst>${ln(6350)}${ln(12700)}${ln(19050)}</a:lnStyleLst><a:effectStyleLst>${three('<a:effectStyle><a:effectLst/></a:effectStyle>')}</a:effectStyleLst><a:bgFillStyleLst>${three(fill)}</a:bgFillStyleLst></a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>`;
}
