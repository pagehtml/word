// The colors and fonts a document names once: custom properties of
// `:root`, which the rest of the stylesheet and the text use as `var(--name)`. A color goes on in
// the model with its name and its value together, `var(--pagehtml-theme-accent-1,#4472c4)`, which is a color
// wherever CSS is read: who paints takes the value, and who writes the file writes the name
// alone. A family's name goes at the end of its chain, where no font answers to it.
import { parseDeclarations, topRules, type Declaration } from './css';
import { familiesOf, uncommented } from './cssstring';
import { isInk } from './inks';

export interface Theme { colors: Map<string, { css: string; hex: string }>; fonts: Map<string, string[]>; /** Names defined as what is neither, or by what is not there. */ bad: string[]; /** `--pagehtml-hebrew-numbers: clean` (page.ts, formatCounter). */ clean?: true }

const NAME = String.raw`--[\w-]+`;
const HEX = /^#(?:[\da-f]{3}|[\da-f]{6})$/i;
/** Another color of the theme, lighter or darker: `hsl(from var(--pagehtml-theme-accent-1) h s calc(l * 0.4 + 60))` (CSS Color 5). */
const SHADE = new RegExp(String.raw`^hsl\(\s*from\s+var\(\s*(${NAME})\s*\)\s+h\s+s\s+calc\(\s*l\s*\*\s*(\d*\.?\d+)\s*(?:\+\s*(\d*\.?\d+)\s*)?\)\s*\)$`, 'i');

const six = (hex: string) => (hex.length === 4 ? `#${[...hex.slice(1)].map((c) => c + c).join('')}` : hex).toLowerCase();

/** A color with its lightness, 0 to 1, made by `f`. As Word lightens one, and hsl() of CSS. */
export function relit(hex: string, f: (l: number) => number): string {
  const [r, g, b] = [1, 3, 5].map((i) => parseInt(six(hex).slice(i, i + 2), 16) / 255), top = Math.max(r, g, b), low = Math.min(r, g, b), c = top - low, l = (top + low) / 2;
  const h = !c ? 0 : top === r ? ((g - b) / c + 6) % 6 : top === g ? (b - r) / c + 2 : (r - g) / c + 4, s = !c ? 0 : c / (1 - Math.abs(2 * l - 1));
  const l2 = Math.min(1, Math.max(0, f(l))), a = s * Math.min(l2, 1 - l2), at = (n: number) => { const k = (n + h * 2) % 12; return l2 - a * Math.max(-1, Math.min(k - 3, 9 - k, 1)); };
  return `#${[at(0), at(8), at(4)].map((x) => Math.round(x * 255).toString(16).padStart(2, '0')).join('')}`;
}

const isRoot = (prelude: string) => prelude.trim().toLowerCase() === ':root';
const NONE: Theme = { colors: new Map(), fonts: new Map(), bad: [] };
let last: { css: string; theme: Theme } | undefined;

/** What `:root` of a stylesheet names. */
export function themeOf(css: readonly string[]): Theme {
  const all = css.join('\n');
  if (!all.includes(':root')) return NONE;
  if (last?.css === all) return last.theme;
  const said = new Map<string, string>();
  for (const text of css) for (const r of topRules(text)) if (isRoot(r.prelude)) for (const d of parseDeclarations(uncommented(r.body))) if (d.property.startsWith('--')) said.set(d.property, d.value);
  const theme: Theme = { colors: new Map(), fonts: new Map(), bad: [] };
  const hexOf = (v: string, seen: string[]): string | undefined => {
    if (HEX.test(v)) return six(v);
    const m = SHADE.exec(v), of = m && !seen.includes(m[1]) ? said.get(m[1]) : undefined, hex = of && hexOf(of, [...seen, m![1]]);
    return hex ? relit(hex, (l) => l * +m![2] + +(m![3] ?? 0) / 100) : undefined;
  };
  for (const [name, v] of said) {
    if (isInk(name, v)) continue;
    if (name.startsWith('--pagehtml-ink-')) { theme.bad.push(name); continue; }
    if (name === '--pagehtml-hebrew-numbers' && /^\s*(none|clean)\s*$/.test(v)) { if (v.trim() === 'clean') theme.clean = true; continue; }
    const hex = hexOf(v, [name]);
    if (hex) theme.colors.set(name, { css: v, hex });
    else if (/^\s*["']/.test(v) && !/[(){};]/.test(v)) theme.fonts.set(name, familiesOf(v));
    else theme.bad.push(name);
  }
  last = { css: all, theme };
  return theme;
}

const USE = new RegExp(String.raw`var\(\s*(${NAME})\s*(?:,[^()]*)?\)`, 'g');
const MARK = /^var\((--[\w-]+)\)$/;

/** A value with the theme's names in it answered; null when one is not there. */
export function answered(d: Declaration, theme: Theme): Declaration | null {
  if (!d.value.includes('var(') || d.property.startsWith('--')) return d;
  let bad = false;
  const value = d.value.replace(USE, (_, name: string) => {
    if (d.property === 'font-family') { const f = theme.fonts.get(name); if (f) return [...f, `var(${name})`].map((x) => `"${x}"`).join(', '); bad = true; return ''; }
    const c = theme.colors.get(name);
    if (!c) bad = true;
    return c ? `var(${name},${c.hex})` : '';
  });
  return bad ? null : { ...d, value };
}

/** A color as the model holds it, from one as the file writes it. */
export const themed = (color: string, theme: Theme): string => answered({ property: 'color', value: color, important: false }, theme)?.value ?? '#000';
/** A color as the file writes it: the name alone. */
export const namedColor = (color: string): string => color.replace(USE, 'var($1)');
/** Declarations as the file writes them: names of the theme, with no values. */
export const asWritten = (css: string): string => (css.includes('var(') ? namedColor(css).replace(/(?:"[^"]*",\s*)*"var\((--[\w-]+)\)"/g, 'var($1)') : css);
/** What is painted. */
export const plainColor = (color: string): string => color.replace(/var\(--[\w-]+,\s*([^()]*)\)/g, '$1');
/** The name a color goes by in the theme. */
export const colorName = (color: string | undefined): string | undefined => /^var\((--[\w-]+)/.exec(color ?? '')?.[1];

/** The families of a chain, without the name it goes by; and that name. */
export const realFonts = (chain: readonly string[]): string[] => (MARK.test(chain[chain.length - 1] ?? '') ? chain.slice(0, -1) : [...chain]);
export const fontName = (chain: readonly string[] | undefined): string | undefined => MARK.exec(chain?.[chain.length - 1] ?? '')?.[1];
/** The chain a name of the theme stands for, as the model holds it. */
export const themeFont = (name: string, theme: Theme): string[] | undefined => { const f = theme.fonts.get(name); return f && [...f, `var(${name})`]; };

/** The stylesheet with these names in its theme; null takes one out. What is said of a name twice is said once. */
export function changeTheme(css: readonly string[], set: Record<string, string | null>): string[] {
  const out = [...css], left = { ...set };
  for (let i = 0; i < out.length; i++) for (const r of topRules(out[i]).reverse()) {
    if (!isRoot(r.prelude)) continue;
    const ds = parseDeclarations(r.body).filter((d) => set[d.property] !== null).map((d) => { if (!(d.property in set)) return d; delete left[d.property]; return { ...d, value: set[d.property]! }; });
    const add = Object.entries(left).filter(([, v]) => v !== null).map(([property, value]) => ({ property, value: value! }));
    for (const k of Object.keys(left)) delete left[k];
    out[i] = `${out[i].slice(0, r.open + 1)} ${[...ds, ...add].map((d) => `${d.property}: ${d.value};`).join(' ')} ${out[i].slice(r.close)}`;
  }
  const more = Object.entries(left).filter(([, v]) => v !== null);
  if (more.length) out[0] = `:root { ${more.map(([k, v]) => `${k}: ${v};`).join(' ')} }\n${out[0] ?? ''}`;
  return out;
}

/** A lighter or darker color of the theme: its name, and what it is. `by`: 0.4 is 40% lighter, -0.25 a quarter darker. */
export function shadeOf(name: string, by: number): { name: string; css: string } {
  const n = Math.round(Math.abs(by) * 100), k = +(1 - Math.abs(by)).toFixed(3), more = +(100 - k * 100).toFixed(1);
  return by > 0 ? { name: `${name}-lighter-${n}`, css: `hsl(from var(${name}) h s calc(l * ${k} + ${more}))` } : { name: `${name}-darker-${n}`, css: `hsl(from var(${name}) h s calc(l * ${k}))` };
}
/** The other way: which color a name lightens, and by how much. */
export function shadeIn(name: string, theme: Theme): { of: string; by: number } {
  const m = SHADE.exec(theme.colors.get(name)?.css ?? '');
  return m ? { of: m[1], by: m[3] ? +m[3] / 100 : +m[2] - 1 } : { of: name, by: 0 };
}
