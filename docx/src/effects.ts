// Effects of letters: Word's shadow, glow, outline and fill (w14, and the four old
// ones of w:rPr) → text-shadow, -webkit-text-stroke and the color, and back.
import { shadowsOf, type LetterLook } from '../../document/src/letters';
import { colorIn, treeOf, type Paints } from './shapes';

/** As Word's file says them, each in its own markup; the theme they take colors from is known later. */
export interface RawEffects { shadow?: string; glow?: string; edge?: string; ink?: string; /** `shadow`, `outline`, `emboss` or `imprint`; `none` takes it off. */ old?: string }
const EMU = 12700;
const OLD = ['shadow', 'outline', 'emboss', 'imprint'];
export function readEffects(rpr: string): RawEffects {
  if (!/<w14:|<w:(?:shadow|outline|emboss|imprint)\b/.test(rpr)) return {};
  const own = (tag: string) => rpr.match(new RegExp(`<w14:${tag}(?:\\s[^>]*)?(?:/>|>[\\s\\S]*?</w14:${tag}>)`))?.[0], out: RawEffects = {};
  for (const [k, tag] of [['shadow', 'shadow'], ['glow', 'glow'], ['edge', 'textOutline'], ['ink', 'textFill']] as const) { const x = own(tag); if (x) out[k] = x; }
  for (const k of OLD) { const m = rpr.match(new RegExp(`<w:${k}(?: w:val="(\\w+)")?/>`)); if (m) { if (!m[1] || /^(1|true|on)$/.test(m[1])) out.old = k; else out.old ??= 'none'; } }
  return out;
}

const pt = (v: number) => (Math.abs(v) < 0.005 ? '0' : `${+v.toFixed(2)}pt`);
/** A color of Word's as CSS says it. w14 says how much shows through where a: says how much covers. */
function colorOf(x: string, theme: Paints): string | undefined {
  const c = colorIn(treeOf(x.replace(/<(\/?)w14:/g, '<$1a:').replace(/ w14:/g, ' ').replace(/<a:alpha val="(\d+)"/g, (_m, v: string) => `<a:alpha val="${100000 - +v}"`)), theme);
  if (!c) return undefined;
  if (c.opacity >= 0.999) return c.color;
  return `rgba(${[1, 3, 5].map((i) => parseInt(c.color.slice(i, i + 2), 16)).join(', ')}, ${+c.opacity.toFixed(3)})`;
}
const inside = (x: string, tag: string) => x.match(new RegExp(`<w14:${tag}(?:\\s[^>]*)?>([\\s\\S]*?)</w14:${tag}>`))?.[1];
const at = (x: string, name: string) => { const v = x.match(/^<[^>]*>/)![0].match(new RegExp(` w14:${name}="(-?[\\d.]+)"`))?.[1]; return v === undefined ? undefined : +v; };
/** The color in the middle of a fill that goes from one to another. */
const middle = (grad: string) => { const s = [...grad.matchAll(/<w14:gs(?:\s[^>]*)?>([\s\S]*?)<\/w14:gs>/g)]; return s[s.length >> 1]?.[1]; };
/** The same where it falls between two: halfway. */
const blend = (a: string | undefined, b: string | undefined) => (a && b && /^#\w{6}$/.test(a) && /^#\w{6}$/.test(b) ? `#${[1, 3, 5].map((i) => Math.round((parseInt(a.slice(i, i + 2), 16) + parseInt(b.slice(i, i + 2), 16)) / 2).toString(16).padStart(2, '0')).join('')}` : b);
const between = (grad: string, theme: Paints) => { const s = [...grad.matchAll(/<w14:gs(?:\s[^>]*)?>([\s\S]*?)<\/w14:gs>/g)].map((m) => colorOf(m[1], theme)), k = s.length >> 1; return s.length % 2 ? s[k] : blend(s[k - 1], s[k]); };

export interface Effects { /** `text-shadow`. */ shadow?: string; /** `-webkit-text-stroke`. */ edge?: string; /** The color of the letters, in place of theirs. */ ink?: string; /** What is in Word and is not here. */ lost?: true }
export function effectsOf(raw: RawEffects, theme: Paints, size: number, color: string): Effects {
  const out: Effects = {}, shadows: string[] = [];
  if (raw.shadow && at(raw.shadow, 'sx') !== 0) {
    const c = colorOf(raw.shadow.replace(/^<[^>]*>/, ''), theme), far = (at(raw.shadow, 'dist') ?? 0) / EMU, dir = ((at(raw.shadow, 'dir') ?? 0) / 60000 / 180) * Math.PI;
    if (c) shadows.push(`${pt(far * Math.cos(dir))} ${pt(far * Math.sin(dir))} ${pt((at(raw.shadow, 'blurRad') ?? 0) / EMU)} ${c}`);
  }
  if (raw.glow && at(raw.glow, 'rad')) { const c = colorOf(raw.glow.replace(/^<[^>]*>/, ''), theme); if (c) shadows.push(`0 0 ${pt(at(raw.glow, 'rad')! / EMU)} ${c}`); }
  if (raw.edge && !/<w14:noFill\/>/.test(raw.edge)) {
    const c = colorOf(inside(raw.edge, 'solidFill') ?? middle(raw.edge) ?? '', theme), width = (at(raw.edge, 'w') ?? 9525) / EMU;
    if (c && width) out.edge = `${pt(width)} ${c}`;
  }
  if (raw.ink) {
    if (/^<w14:textFill\b[^>]*>\s*<w14:noFill\/>/.test(raw.ink)) out.ink = 'transparent';
    else { const grad = inside(raw.ink, 'gradFill'), c = grad ? between(grad, theme) : colorOf(inside(raw.ink, 'solidFill') ?? '', theme); if (c) out.ink = c; if (grad) out.lost = true; }
  }
  // The old ones have no size of their own: a share of the letters'.
  const half = size / 2;
  if (raw.old === 'shadow' && !shadows.length) shadows.push(`${pt(half / 18)} ${pt(half / 18)} 0 #a6a6a6`);
  if (raw.old === 'outline' && !out.edge) { out.edge = `${pt(Math.max(0.25, half / 40))} ${color}`; out.ink ??= '#ffffff'; }
  if (raw.old === 'emboss' || raw.old === 'imprint') { const d = (raw.old === 'emboss' ? 1 : -1) * Math.max(0.4, half / 24); shadows.push(`${pt(d)} ${pt(d)} 0 #808080`); out.ink ??= color === '#000' || color === '#000000' ? '#d9d9d9' : undefined; }
  if (shadows.length) out.shadow = shadows.join(', ');
  return out;
}

// The way back.

const emu = (px: number) => Math.round(px * 9525);
/** `hex`: RRGGBB of a color. */
const w14Color = (css: string, hex: (c: string) => string | undefined) => {
  const a = /^rgba\(.*?([\d.]+)\s*\)$/.exec(css)?.[1], through = a === undefined ? 0 : Math.round((1 - +a) * 100000), solid = a === undefined ? css : css.replace(/^rgba\((.*),[^,]*\)$/, 'rgb($1)');
  return `<w14:srgbClr w14:val="${(hex(solid) ?? '000000').replace(/~.*/, '')}">${through ? `<w14:alpha w14:val="${through}"/>` : ''}</w14:srgbClr>`;
};
export const NO_EFFECTS = {
  glow: '<w14:glow w14:rad="0"><w14:srgbClr w14:val="000000"/></w14:glow>',
  shadow: '<w14:shadow w14:blurRad="0" w14:dist="0" w14:dir="0" w14:sx="0" w14:sy="0" w14:kx="0" w14:ky="0" w14:algn="none"><w14:srgbClr w14:val="000000"/></w14:shadow>',
  textOutline: '<w14:textOutline w14:w="0" w14:cap="flat" w14:cmpd="sng" w14:algn="ctr"><w14:noFill/><w14:prstDash w14:val="solid"/><w14:round/></w14:textOutline>',
};
export function effectProps(s: LetterLook & { color: string }, hex: (c: string) => string | undefined): Record<string, string> {
  const own = (c: string) => (/^currentcolor$/i.test(c) ? s.color : c), all = shadowsOf(s.shadow), glow = all.find((x) => !x.x && !x.y && x.blur), cast = all.find((x) => x !== glow);
  const deg = cast ? ((Math.atan2(cast.y, cast.x) * 180) / Math.PI + 360) % 360 : 0, edge = s.stroke?.match(/^([\d.]+)px (.+)$/);
  return {
    glow: glow ? `<w14:glow w14:rad="${emu(glow.blur)}">${w14Color(own(glow.color), hex)}</w14:glow>` : NO_EFFECTS.glow,
    shadow: cast ? `<w14:shadow w14:blurRad="${emu(cast.blur)}" w14:dist="${emu(Math.hypot(cast.x, cast.y))}" w14:dir="${Math.round(deg * 60000)}" w14:sx="100000" w14:sy="100000" w14:kx="0" w14:ky="0" w14:algn="tl">${w14Color(own(cast.color), hex)}</w14:shadow>` : NO_EFFECTS.shadow,
    textOutline: edge ? `<w14:textOutline w14:w="${emu(+edge[1])}" w14:cap="flat" w14:cmpd="sng" w14:algn="ctr"><w14:solidFill>${w14Color(own(edge[2]), hex)}</w14:solidFill><w14:prstDash w14:val="solid"/><w14:round/></w14:textOutline>` : NO_EFFECTS.textOutline,
    ...(/^transparent$|^rgba\(/.test(s.color) ? { textFill: s.color === 'transparent' ? '<w14:textFill><w14:noFill/></w14:textFill>' : fillOf(s.color, hex) } : {}),
  };
}
export const fillOf = (color: string, hex: (c: string) => string | undefined) => `<w14:textFill><w14:solidFill>${w14Color(color, hex)}</w14:solidFill></w14:textFill>`;
