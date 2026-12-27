// What Word draws: shapes, lines, text boxes and groups of them, in DrawingML (wps, wpg,
// wpc) and in the older VML, read into one form, and drawn as SVG.
// Lengths are in points, from the corner of the whole drawing.
import { pathSteps, pathWalk, type ArtKind } from '../../document/src/svg';
import { textWidth } from './chart';
import { familyOf } from './text';

/** A small tree of a piece of XML, which keeps where each element is. */
export interface X { name: string; a: Record<string, string>; kids: X[]; /** The whole element, and what is in it. */ from: number; to: number; in: number; out: number }
export function treeOf(xml: string): X {
  const root: X = { name: '', a: {}, kids: [], from: 0, to: xml.length, in: 0, out: xml.length }, open = [root];
  for (const m of xml.matchAll(/<(\/?)([\w:.-]+)((?:\s+[\w:.-]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>/g)) {
    if (m[1]) { const i = open.map((x) => x.name).lastIndexOf(m[2]); if (i > 0) { const x = open[i]; x.out = m.index; x.to = m.index + m[0].length; open.length = i; } continue; }
    const x: X = { name: m[2], a: Object.fromEntries([...m[3].matchAll(/([\w:.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)].map((q) => [q[1], q[2] ?? q[3]])), kids: [], from: m.index, to: m.index + m[0].length, in: m.index + m[0].length, out: m.index + m[0].length };
    open.at(-1)!.kids.push(x);
    if (!m[4]) open.push(x);
  }
  return root;
}
export const kid = (x: X | undefined, name: string) => x?.kids.find((k) => k.name === name);
export const deep = (x: X | undefined, name: string): X | undefined => { for (const k of x?.kids ?? []) { const hit = k.name === name ? k : deep(k, name); if (hit) return hit; } return undefined; };

export interface Pen { color: string; opacity: number; width: number; dash?: number[]; cap?: 'round' | 'square'; join?: 'round' | 'bevel'; from?: string; to?: string }
/** A line of words in a drawing: its baseline starts, or has its middle or its end, at the corner of its item. Points. */
export interface Label { text: string; size: number; color: string; bold: boolean; italic: boolean; family?: string; anchor: 'start' | 'middle' | 'end'; rtl: boolean; /** Along a path, in points from where it stands. */ on?: { d: string; at: number; art?: ArtKind } }
/** One shape in a drawing. */
export interface Item {
  x: number; y: number; w: number; h: number;
  /** Degrees, clockwise, about its middle; and its mirror. */
  turn: number; flip: [boolean, boolean];
  /** One of Word's shapes by name, or a path in the units of its own box. */
  label?: Label; /** Word stretches its words to a shape the format has not (WordArt). */ warp?: true; shape?: string; adjust: Record<string, number>; path?: { d: string; open?: boolean; bare?: boolean }[];
  fill?: { color: string; opacity: number }; pen?: Pen;
  /** The relation of a picture that fills it, and what is cut of it (shares: top, right, bottom, left). */
  picture?: string; crop?: number[];
  text?: { xml: string; inset: [number, number, number, number]; at: 'start' | 'center' | 'end'; color?: string; sideways?: number; /** The box grows with its text; one that does not cuts it. */ grows?: true; /** One of a run of boxes: which, and its place in it; or, as the older way says it, its own name and the next one's. */ link?: { of: string; seq: number } | { id: string; next?: string } };
}
export interface Paints { color(name: string): string | undefined; resolve?(font: string): string | undefined }
/** The fonts of words that name none: Word's theme, for Latin letters and for Hebrew ones. */
export const bodyFont = (theme: Paints) => [theme.resolve?.('theme:minorHAnsi') ?? 'Calibri', theme.resolve?.('theme:minorBidi') ?? 'Arial'].join(';');

const EMU = 12700;
const hex = (n: number) => Math.round(Math.max(0, Math.min(255, n))).toString(16).padStart(2, '0');
const rgbOf = (c: string) => [0, 2, 4].map((i) => parseInt(c.slice(i, i + 2), 16));
/** A color over white: the boxes of the format have none that shows what is under it. */
export const overWhite = (color: string, opacity: number) => (opacity >= 1 ? color : `#${rgbOf(color.slice(1)).map((v) => hex(v * opacity + 255 * (1 - opacity))).join('')}`);
const NAMES: Record<string, string> = { black: '000000', white: 'ffffff', red: 'ff0000', green: '008000', blue: '0000ff', yellow: 'ffff00', gray: '808080', grey: '808080', silver: 'c0c0c0', maroon: '800000', purple: '800080', fuchsia: 'ff00ff', lime: '00ff00', olive: '808000', navy: '000080', teal: '008080', aqua: '00ffff', cyan: '00ffff', magenta: 'ff00ff', orange: 'ffa500', window: 'ffffff', windowtext: '000000', ltgray: 'c0c0c0', dkgray: '808080' };

/** A DrawingML color with what is done to it. `of`: an element that holds one. */
export function colorIn(of: X | undefined, theme: Paints): { color: string; opacity: number } | undefined {
  const c = of?.kids.find((k) => /^a:(srgb|scheme|sys|prst)Clr$/.test(k.name));
  if (!c) return undefined;
  const base = c.name === 'a:srgbClr' ? c.a.val : c.name === 'a:sysClr' ? c.a.lastClr ?? (c.a.val === 'window' ? 'ffffff' : '000000') : c.name === 'a:prstClr' ? NAMES[c.a.val?.toLowerCase()] : theme.color(c.a.val);
  if (!base || !/^[\da-f]{6}$/i.test(base)) return undefined;
  let rgb = rgbOf(base).map((v) => v / 255), opacity = 1;
  for (const k of c.kids) {
    const v = +(k.a.val ?? 100000) / 100000;
    if (k.name === 'a:alpha') opacity = v;
    else if (k.name === 'a:shade') rgb = rgb.map((x) => x * v);
    else if (k.name === 'a:tint') rgb = rgb.map((x) => 1 - (1 - x) * v);
    else if (k.name === 'a:lumMod' || k.name === 'a:lumOff') {
      const hi = Math.max(...rgb), lo = Math.min(...rgb), l = (hi + lo) / 2, L = Math.max(0, Math.min(1, k.name === 'a:lumMod' ? l * v : l + v));
      // The same hue and saturation at another lightness.
      const s = hi === lo ? 0 : (hi - lo) / (1 - Math.abs(2 * l - 1)), chroma = (1 - Math.abs(2 * L - 1)) * s;
      rgb = rgb.map((x) => (hi === lo ? L : L + ((x - l) / (hi - lo)) * chroma));
    }
  }
  return { color: `#${rgb.map((v) => hex(v * 255)).join('')}`, opacity };
}

const DASHES: Record<string, number[]> = { sysDot: [1, 1], dot: [1, 3], dash: [4, 3], lgDash: [8, 3], dashDot: [4, 3, 1, 3], lgDashDot: [8, 3, 1, 3], lgDashDotDot: [8, 3, 1, 3, 1, 3], sysDash: [3, 1], sysDashDot: [3, 1, 1, 1], sysDashDotDot: [3, 1, 1, 1, 1, 1], shortdot: [1, 1], shortdash: [3, 1], shortdashdot: [3, 1, 1, 1], longdash: [8, 3], dashdot: [4, 3, 1, 3], longdashdot: [8, 3, 1, 3], '1 1': [1, 1], '3 1': [3, 1] };

/** The values of a shape's formulas (`a:gdLst`), by name. */
function guides(x: X | undefined, w: number, h: number, more: Record<string, number> = {}): (v: string | undefined) => number {
  const ss = Math.min(w, h), g: Record<string, number> = { w, h, l: 0, t: 0, r: w, b: h, hc: w / 2, vc: h / 2, wd2: w / 2, hd2: h / 2, wd4: w / 4, hd4: h / 4, wd3: w / 3, hd3: h / 3, wd5: w / 5, hd5: h / 5, wd6: w / 6, hd6: h / 6, wd8: w / 8, hd8: h / 8, wd10: w / 10, hd10: h / 10, ss, ls: Math.max(w, h), ssd2: ss / 2, ssd4: ss / 4, ssd6: ss / 6, ssd8: ss / 8, ssd16: ss / 16, ssd32: ss / 32, cd2: 10800000, cd4: 5400000, cd8: 2700000, '3cd4': 16200000, '3cd8': 8100000, '5cd8': 13500000, '7cd8': 18900000, ...more };
  const val = (v: string | undefined) => (v === undefined ? 0 : g[v] ?? (Number.isFinite(+v) ? +v : 0)), rad = (v: number) => (v / 60000 / 180) * Math.PI;
  for (const list of ['a:avLst', 'a:gdLst']) for (const d of kid(x, list)?.kids ?? []) {
    const [op, ...rest] = (d.a.fmla ?? '').trim().split(/\s+/), [p, q, r] = rest.map(val);
    const v = op === 'val' ? p : op === '*/' ? (p * q) / (r || 1) : op === '+-' ? p + q - r : op === '+/' ? (p + q) / (r || 1) : op === 'abs' ? Math.abs(p) : op === 'max' ? Math.max(p, q) : op === 'min' ? Math.min(p, q) : op === 'pin' ? Math.max(p, Math.min(q, r))
      : op === '?:' ? (p > 0 ? q : r) : op === 'sqrt' ? Math.sqrt(p) : op === 'mod' ? Math.hypot(p, q, r) : op === 'sin' ? p * Math.sin(rad(q)) : op === 'cos' ? p * Math.cos(rad(q)) : op === 'tan' ? p * Math.tan(rad(q)) : op === 'at2' ? ((Math.atan2(q, p) * 180) / Math.PI) * 60000 : op === 'cat2' ? p * Math.cos(Math.atan2(r, q)) : op === 'sat2' ? p * Math.sin(Math.atan2(r, q)) : undefined;
    if (v !== undefined && d.a.name) g[d.a.name] = v;
  }
  return val;
}

const n = (v: number) => `${+v.toFixed(2)}`;
/** Paths of a shape's own (`a:custGeom`), in a box `w` by `h`. */
function customPaths(geom: X, w: number, h: number): Item['path'] {
  return (kid(geom, 'a:pathLst')?.kids ?? []).map((p) => {
    const pw = +(p.a.w ?? 0) || w * EMU, ph = +(p.a.h ?? 0) || h * EMU, val = guides(geom, w * EMU, h * EMU), kx = w / pw, ky = h / ph;
    let d = '', cx = 0, cy = 0, closed = false;
    const pts = (c: X) => c.kids.filter((k) => k.name === 'a:pt').map((k) => [val(k.a.x) * kx, val(k.a.y) * ky] as const);
    for (const c of p.kids) {
      const q = pts(c), last = q.at(-1);
      if (c.name === 'a:close') { d += 'Z'; closed = true; continue; }
      if (c.name === 'a:arcTo') {
        const rx = val(c.a.wR) * kx, ry = val(c.a.hR) * ky, from = (val(c.a.stAng) / 60000 / 180) * Math.PI, by = (val(c.a.swAng) / 60000 / 180) * Math.PI, ox = cx - rx * Math.cos(from), oy = cy - ry * Math.sin(from), steps = Math.max(1, Math.ceil(Math.abs(by) / Math.PI));
        for (let i = 1; i <= steps; i++) { const a = from + (by * i) / steps; cx = ox + rx * Math.cos(a); cy = oy + ry * Math.sin(a); d += `A${n(rx)} ${n(ry)} 0 0 ${by > 0 ? 1 : 0} ${n(cx)} ${n(cy)}`; }
        continue;
      }
      const op = { 'a:moveTo': 'M', 'a:lnTo': 'L', 'a:cubicBezTo': 'C', 'a:quadBezTo': 'Q' }[c.name];
      if (!op || !last) continue;
      d += op + q.map((v) => `${n(v[0])} ${n(v[1])}`).join(' ');
      [cx, cy] = last;
    }
    return { d, ...(closed ? {} : { open: true }), ...(p.a.fill === 'none' ? { bare: true } : {}) };
  }).filter((p) => p.d);
}

type Path = { d: string; open?: boolean; bare?: boolean };
/** Word's shapes by name, in a box `w` by `h`; undefined: one that is not known here. */
export function preset(name: string, w: number, h: number, adj: Record<string, number>): Path[] | undefined {
  const s = Math.min(w, h), a = (k: number, or: number) => (adj[k === 1 && adj.adj !== undefined ? 'adj' : `adj${k}`] ?? or) / 100000;
  const poly = (...p: number[]): Path[] => [{ d: `M${n(p[0])} ${n(p[1])}${Array.from({ length: p.length / 2 - 1 }, (_, i) => `L${n(p[2 * i + 2])} ${n(p[2 * i + 3])}`).join('')}Z` }];
  const open = (d: string): Path[] => [{ d, open: true }];
  const arrow = (L: number, T: number) => { const head = Math.min(L, a(2, 50000) * Math.min(L, T)), k = (T * (1 - Math.min(1, a(1, 50000)))) / 2; return [0, k, L - head, k, L - head, 0, L, T / 2, L - head, T, L - head, T - k, 0, T - k]; };
  const mapped = (p: number[], f: (x: number, y: number) => [number, number]) => poly(...Array.from({ length: p.length / 2 }, (_, i) => f(p[2 * i], p[2 * i + 1])).flat());
  switch (name) {
    case 'triangle': case 'flowChartExtract': return poly(w * a(1, 50000), 0, w, h, 0, h);
    case 'rtTriangle': return poly(0, 0, w, h, 0, h);
    case 'diamond': case 'flowChartDecision': return poly(w / 2, 0, w, h / 2, w / 2, h, 0, h / 2);
    case 'parallelogram': case 'flowChartInputOutput': { const k = name === 'parallelogram' ? s * a(1, 25000) : w / 5; return poly(k, 0, w, 0, w - k, h, 0, h); }
    case 'trapezoid': { const k = s * a(1, 25000); return poly(k, 0, w - k, 0, w, h, 0, h); }
    case 'vmlTrapezoid': return poly(0, 0, w, 0, w * 0.75, h, w * 0.25, h);
    case 'hexagon': case 'flowChartPreparation': { const k = name === 'hexagon' ? s * a(1, 25000) : w / 5; return poly(k, 0, w - k, 0, w, h / 2, w - k, h, k, h, 0, h / 2); }
    case 'octagon': { const k = s * a(1, 29289); return poly(k, 0, w - k, 0, w, k, w, h - k, w - k, h, k, h, 0, h - k, 0, k); }
    case 'pentagon': return poly(w / 2, 0, w, h * 0.382, w * 0.809, h, w * 0.191, h, 0, h * 0.382);
    case 'plus': case 'mathPlus': { const k = s * a(1, 25000); return poly(k, 0, w - k, 0, w - k, k, w, k, w, h - k, w - k, h - k, w - k, h, k, h, k, h - k, 0, h - k, 0, k, k, k); }
    case 'homePlate': { const k = s * a(1, 50000); return poly(0, 0, w - k, 0, w, h / 2, w - k, h, 0, h); }
    case 'chevron': { const k = s * a(1, 50000); return poly(0, 0, w - k, 0, w, h / 2, w - k, h, 0, h, k, h / 2); }
    case 'rightArrow': return poly(...arrow(w, h));
    case 'leftArrow': return mapped(arrow(w, h), (x, y) => [w - x, y]);
    case 'downArrow': return mapped(arrow(h, w), (x, y) => [y, x]);
    case 'upArrow': return mapped(arrow(h, w), (x, y) => [y, h - x]);
    case 'leftRightArrow': case 'upDownArrow': {
      const [L, T] = name === 'leftRightArrow' ? [w, h] : [h, w], k = Math.min(L / 2, a(2, 50000) * Math.min(L, T)), q = (T * (1 - Math.min(1, a(1, 50000)))) / 2;
      return mapped([0, T / 2, k, 0, k, q, L - k, q, L - k, 0, L, T / 2, L - k, T, L - k, T - q, k, T - q, k, T], (x, y) => (name === 'leftRightArrow' ? [x, y] : [y, x]));
    }
    case 'star5': return poly(...Array.from({ length: 10 }, (_, i) => { const r = i % 2 ? 0.382 : 1, t = (Math.PI * i) / 5; return [w / 2 + (w / 2) * r * Math.sin(t) * 1.05, h * 0.5528 - h * 0.5528 * r * Math.cos(t)]; }).flat());
    case 'leftBracket': { const r = s * a(1, 8333); return open(`M${n(w)} 0A${n(w)} ${n(r)} 0 0 0 0 ${n(r)}V${n(h - r)}A${n(w)} ${n(r)} 0 0 0 ${n(w)} ${n(h)}`); }
    case 'rightBracket': { const r = s * a(1, 8333); return open(`M0 0A${n(w)} ${n(r)} 0 0 1 ${n(w)} ${n(r)}V${n(h - r)}A${n(w)} ${n(r)} 0 0 1 0 ${n(h)}`); }
    case 'bracketPair': { const r = s * a(1, 16667); return open(`M${n(r)} 0A${n(r)} ${n(r)} 0 0 0 0 ${n(r)}V${n(h - r)}A${n(r)} ${n(r)} 0 0 0 ${n(r)} ${n(h)}M${n(w - r)} 0A${n(r)} ${n(r)} 0 0 1 ${n(w)} ${n(r)}V${n(h - r)}A${n(r)} ${n(r)} 0 0 1 ${n(w - r)} ${n(h)}`); }
    case 'leftBrace': case 'rightBrace': {
      const r = s * a(1, 8333), m = h * a(2, 50000), c = w / 2, L = name === 'leftBrace', X = (x: number) => n(L ? x : w - x), f = L ? 0 : 1, g = 1 - f;
      return open(`M${X(w)} 0A${n(c)} ${n(r)} 0 0 ${f} ${X(c)} ${n(r)}V${n(m - r)}A${n(c)} ${n(r)} 0 0 ${g} ${X(0)} ${n(m)}A${n(c)} ${n(r)} 0 0 ${g} ${X(c)} ${n(m + r)}V${n(h - r)}A${n(c)} ${n(r)} 0 0 ${f} ${X(w)} ${n(h)}`);
    }
    case 'bentConnector2': return open(`M0 0H${n(w)}V${n(h)}`);
    case 'bentConnector3': { const x = w * a(1, 50000); return open(`M0 0H${n(x)}V${n(h)}H${n(w)}`); }
    case 'curvedConnector3': { const x = w * a(1, 50000); return open(`M0 0C${n(x / 2)} 0 ${n(x)} ${n(h / 4)} ${n(x)} ${n(h / 2)}C${n(x)} ${n(h * 0.75)} ${n((x + w) / 2)} ${n(h)} ${n(w)} ${n(h)}`); }
    case 'arc': return open(`M${n(w / 2)} 0A${n(w / 2)} ${n(h / 2)} 0 0 1 ${n(w)} ${n(h / 2)}`);
    case 'wedgeRectCallout': case 'wedgeRoundRectCallout': case 'wedgeEllipseCallout': {
      const tx = w / 2 + w * a(1, -20833), ty = h / 2 + h * a(2, 62500), down = Math.abs(ty - h / 2) * w >= Math.abs(tx - w / 2) * h;
      if (name === 'wedgeEllipseCallout') { const t = Math.atan2((ty - h / 2) * w, (tx - w / 2) * h), p = (k: number) => `${n(w / 2 + (w / 2) * Math.cos(t + k))} ${n(h / 2 + (h / 2) * Math.sin(t + k))}`; return [{ d: `M${p(0.2)}A${n(w / 2)} ${n(h / 2)} 0 1 1 ${p(-0.2)}L${n(tx)} ${n(ty)}Z` }]; }
      const lo = (v: number, at: number) => (at < v / 2 ? [v / 6, (v * 5) / 12] : [(v * 7) / 12, (v * 5) / 6]), [p, q] = down ? lo(w, tx) : lo(h, ty);
      const top = down && ty < h / 2 ? [p, 0, tx, ty, q, 0] : [], right = !down && tx > w / 2 ? [w, p, tx, ty, w, q] : [], bottom = down && ty >= h / 2 ? [q, h, tx, ty, p, h] : [], left = !down && tx <= w / 2 ? [0, q, tx, ty, 0, p] : [];
      return poly(0, 0, ...top, w, 0, ...right, w, h, ...bottom, 0, h, ...left);
    }
    case 'round1Rect': case 'round2SameRect': case 'round2DiagRect': case 'snip1Rect': case 'snip2SameRect': case 'snip2DiagRect': {
      // The corners that are cut, from the top left on: by the first number, and by the second.
      const p = s * Math.min(0.5, a(1, 16667)), q = s * Math.min(0.5, a(2, 0)), [tl, tr, br, bl] = /1/.test(name) ? [0, p, 0, 0] : /Same/.test(name) ? [p, p, q, q] : name === 'snip2DiagRect' ? [s * Math.min(0.5, a(1, 0)), s * Math.min(0.5, a(2, 16667)), s * Math.min(0.5, a(1, 0)), s * Math.min(0.5, a(2, 16667))] : [p, q, p, q];
      const to = (r: number, x: number, y: number) => (r ? (name.startsWith('snip') ? `L${n(x)} ${n(y)}` : `A${n(r)} ${n(r)} 0 0 1 ${n(x)} ${n(y)}`) : '');
      return [{ d: `M${n(tl)} 0H${n(w - tr)}${to(tr, w, tr)}V${n(h - br)}${to(br, w - br, h)}H${n(bl)}${to(bl, 0, h - bl)}V${n(tl)}${to(tl, tl, 0)}Z` }];
    }
    case 'can': case 'flowChartMagneticDisk': { const r = (s * a(1, 25000)) / 2, e = `A${n(w / 2)} ${n(r)} 0 0`; return [{ d: `M0 ${n(r)}${e} 1 ${n(w)} ${n(r)}V${n(h - r)}${e} 1 0 ${n(h - r)}Z` }, { d: `M0 ${n(r)}${e} 0 ${n(w)} ${n(r)}`, open: true, bare: true }]; }
    case 'wave': case 'doubleWave': case 'flowChartPunchedTape': {
      const k = h * a(1, name === 'doubleWave' ? 6250 : 12500), waves = name === 'doubleWave' ? 2 : 1, L = w / waves;
      const go = (y: number, from: number, by: number) => Array.from({ length: waves }, (_, i) => { const x = from + by * i * L; return `C${n(x + (by * L) / 3)} ${n(y - by * k * 3.3)} ${n(x + (by * 2 * L) / 3)} ${n(y + by * k * 3.3)} ${n(x + by * L)} ${n(y)}`; }).join('');
      return [{ d: `M0 ${n(k)}${go(k, 0, 1)}V${n(h - k)}${go(h - k, w, -1)}Z` }];
    }
    default: return undefined;
  }
}
const ROUND = new Set(['roundRect', 'flowChartAlternateProcess', 'flowChartTerminator']), OVAL = new Set(['ellipse', 'flowChartConnector']), LINE = new Set(['line', 'straightConnector1']), RECT = new Set(['rect', 'flowChartProcess', 'textNoShape', 'flowChartPredefinedProcess']);
/** A shape whose text box can stand for it: it is only a rectangle. */
export const isBox = (i: Item) => !i.path && !i.picture && RECT.has(i.shape ?? 'rect');
export const isKnown = (i: Item) => !!i.path || RECT.has(i.shape ?? 'rect') || ROUND.has(i.shape!) || OVAL.has(i.shape!) || LINE.has(i.shape!) || !!preset(i.shape!, 10, 10, {});

export interface Drawing { svg: string; /** Where its corner is, from the corner of the box Word gives the whole, and its size. */ x: number; y: number; w: number; h: number }
/** The shapes as one drawing. `picture`: the `data:` URL of a relation, when it is one the format has. */
export function draw(items: Item[], w: number, h: number, picture: (rel: string) => string | undefined): Drawing {
  let x0 = 0, y0 = 0, x1 = w, y1 = h;
  const reach = (x: number, y: number, r: number) => { x0 = Math.min(x0, x - r); y0 = Math.min(y0, y - r); x1 = Math.max(x1, x + r); y1 = Math.max(y1, y + r); };
  const body = items.map((i, at) => {
    if (i.label) {
      const l = i.label, esc = (t: string) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');
      return `${l.on ? `<defs><path id="p${at}" d="${esc(l.on.d)}"/></defs>` : ''}<text ${l.on ? `transform="translate(${n(i.x)} ${n(i.y)})"` : i.turn ? `transform="translate(${n(i.x)} ${n(i.y)}) rotate(${n(i.turn)})"` : `x="${n(i.x)}" y="${n(i.y)}"`} font-size="${n(l.size)}"${l.family ? ` font-family="${esc(l.family.split(';').flatMap((f) => familyOf(f)).filter((f, k, a) => a.indexOf(f) === k).map((f) => (/^[\w -]+$/.test(f) ? f : `'${f}'`)).join(', '))}"` : ''}${l.bold ? ' font-weight="bold"' : ''}${l.italic ? ' font-style="italic"' : ''}${l.anchor === 'start' ? '' : ` text-anchor="${l.anchor}"`}${l.rtl ? ' direction="rtl"' : ''} fill="${l.color}">${l.on ? `<textPath href="#p${at}" startOffset="${n(l.on.at * 100)}%"${l.on.art ? ` data-pagehtml-art="${l.on.art}"` : ''}>${esc(l.text)}</textPath>` : esc(l.text)}</text>`;
    }
    const { x, y } = i, pen = i.pen, cx = x + i.w / 2, cy = y + i.h / 2, line = LINE.has(i.shape ?? '') && !i.path;
    const paint = [`fill="${i.fill && !line ? i.fill.color : 'none'}"`, ...(i.fill && !line && i.fill.opacity < 1 ? [`fill-opacity="${n(i.fill.opacity)}"`] : []),
      ...(pen ? [`stroke="${pen.color}"`, `stroke-width="${n(pen.width)}"`, ...(pen.opacity < 1 ? [`stroke-opacity="${n(pen.opacity)}"`] : []), ...(pen.dash ? [`stroke-dasharray="${pen.dash.map((v) => n(v * pen.width)).join(' ')}"`] : []), ...(pen.cap ? [`stroke-linecap="${pen.cap}"`] : []), ...(pen.join ? [`stroke-linejoin="${pen.join}"`] : [])] : [])].join(' ');
    const turned = i.turn || (!line && (i.flip[0] || i.flip[1]));
    const t = turned ? ` transform="translate(${n(cx)} ${n(cy)})${i.turn ? ` rotate(${n(i.turn)})` : ''}${!line && (i.flip[0] || i.flip[1]) ? ` scale(${i.flip[0] ? -1 : 1} ${i.flip[1] ? -1 : 1})` : ''} translate(${n(-cx)} ${n(-cy)})"` : '';
    const half = (pen?.width ?? 0) / 2 * (pen?.from || pen?.to ? 4 : 1), a = (i.turn * Math.PI) / 180;
    for (const [u, v] of [[-1, -1], [1, -1], [-1, 1], [1, 1]]) { const p = (u * i.w) / 2, q = (v * i.h) / 2; reach(cx + p * Math.cos(a) - q * Math.sin(a), cy + p * Math.sin(a) + q * Math.cos(a), half); }
    let out = '';
    if (i.picture) {
      const href = picture(i.picture), [ct, cr, cb, cl] = i.crop ?? [0, 0, 0, 0], W = i.w / (1 - cl - cr), H = i.h / (1 - ct - cb);
      // One cut stands whole where its frame is all of the drawing; elsewhere what is cut off would show, so it is drawn to its frame.
      if (href) out += ct || cr || cb || cl ? (items.length === 1 ? `<image href="${href}" x="${n(x - cl * W)}" y="${n(y - ct * H)}" width="${n(W)}" height="${n(H)}"/>` : `<image href="${href}" x="${n(x)}" y="${n(y)}" width="${n(i.w)}" height="${n(i.h)}"/>`) : `<image href="${href}" x="${n(x)}" y="${n(y)}" width="${n(i.w)}" height="${n(i.h)}"/>`;
      if (!pen) return t ? `<g${t}>${out}</g>` : out;
    }
    const ends = (d: string) => (pen && (pen.from || pen.to) ? heads(d, pen) : '');
    if (line) {
      const [ax, bx] = i.flip[0] ? [x + i.w, x] : [x, x + i.w], [ay, by] = i.flip[1] ? [y + i.h, y] : [y, y + i.h], len = Math.hypot(bx - ax, by - ay) || 1, cut = (e: string | undefined) => (e && e !== 'oval' && pen ? Math.min(len / 3, 2 * Math.max(pen.width, 1)) : 0), k0 = cut(pen?.from) / len, k1 = 1 - cut(pen?.to) / len;
      out += `<line x1="${n(ax + (bx - ax) * k0)}" y1="${n(ay + (by - ay) * k0)}" x2="${n(ax + (bx - ax) * k1)}" y2="${n(ay + (by - ay) * k1)}" ${paint.replace(/^fill="none" ?/, '')}/>${ends(`M${n(ax)} ${n(ay)}L${n(bx)} ${n(by)}`)}`;
    } else if (OVAL.has(i.shape ?? '') && !i.path) out += `<ellipse cx="${n(cx)}" cy="${n(cy)}" rx="${n(i.w / 2)}" ry="${n(i.h / 2)}" ${paint}/>`;
    else {
      const paths = i.path ?? (i.picture || RECT.has(i.shape ?? 'rect') || ROUND.has(i.shape!) ? undefined : preset(i.shape!, i.w, i.h, i.adjust));
      if (paths) for (const p of paths) {
        const at = x || y ? ` transform="translate(${n(x)} ${n(y)})"` : '';
        for (const s of pathSteps(p.d)) if (s[0] !== 'Z') reach(x + (s.at(-2) as number), y + (s.at(-1) as number), half);
        out += `${at && ends(p.d) ? `<g${at}>` : ''}<path d="${p.d}"${at && !ends(p.d) ? at : ''} ${p.open || p.bare ? paint.replace(/^fill="[^"]*"/, 'fill="none"') : paint}/>${ends(p.d)}${at && ends(p.d) ? '</g>' : ''}`;
      } else {
        const r = ROUND.has(i.shape ?? '') ? (i.shape === 'flowChartTerminator' ? i.h / 2 : Math.min(i.w, i.h) * Math.min(0.5, (i.adjust.adj ?? 16667) / 100000)) : 0;
        out += `<rect x="${n(x)}" y="${n(y)}" width="${n(i.w)}" height="${n(i.h)}"${r ? ` rx="${n(r)}"` : ''} ${i.picture ? paint.replace(/^fill="[^"]*"/, 'fill="none"') : paint}/>`;
      }
    }
    return t ? `<g${t}>${out}</g>` : out;
  }).join('');
  const W = Math.max(0.5, x1 - x0), H = Math.max(0.5, y1 - y0);
  return { svg: `<svg xmlns="http://www.w3.org/2000/svg" width="${n(W)}pt" height="${n(H)}pt" viewBox="${n(x0)} ${n(y0)} ${n(W)} ${n(H)}" preserveAspectRatio="none">${body}</svg>`, x: x0, y: y0, w: W, h: H };
}

/** The heads of an arrow at the ends of a path. */
function heads(d: string, pen: Pen): string {
  const steps = pathSteps(d).filter((s) => s[0] !== 'Z'), end = (s: (typeof steps)[number]) => [s.at(-2) as number, s.at(-1) as number];
  if (steps.length < 2) return '';
  const first = steps[0], second = steps[1], last = steps.at(-1)!, before = steps.at(-2)!, k = Math.max(pen.width, 1);
  const one = (kind: string, tip: number[], from: number[]) => {
    const a = Math.atan2(tip[1] - from[1], tip[0] - from[0]), p = (l: number, s: number) => `${n(tip[0] - l * Math.cos(a) - s * Math.sin(a))} ${n(tip[1] - l * Math.sin(a) + s * Math.cos(a))}`;
    if (kind === 'oval') return `<circle cx="${n(tip[0])}" cy="${n(tip[1])}" r="${n(1.5 * k)}" fill="${pen.color}"/>`;
    if (kind === 'arrow' || kind === 'open') return `<path d="M${p(3 * k, 2 * k)}L${p(0, 0)}L${p(3 * k, -2 * k)}" fill="none" stroke="${pen.color}" stroke-width="${n(pen.width)}"/>`;
    return `<path d="M${p(0, 0)}L${p(3 * k, 1.5 * k)}${kind === 'diamond' ? `L${p(3 * k, 0)}` : kind === 'stealth' || kind === 'classic' ? `L${p(2 * k, 0)}` : ''}L${p(3 * k, -1.5 * k)}Z" fill="${pen.color}"/>`;
  };
  return (pen.from ? one(pen.from, end(first), second[0] === 'C' ? [second[1], second[2]] : end(second)) : '') + (pen.to ? one(pen.to, end(last), last[0] === 'C' ? [last[3], last[4]] : end(before)) : '');
}

// ---- DrawingML --------------------------------------------------------------------------

type Move = (x: number, y: number, w: number, h: number) => [number, number, number, number];

function xfrm(x: X | undefined): { x: number; y: number; w: number; h: number; turn: number; flip: [boolean, boolean] } | undefined {
  const off = kid(x, 'a:off'), ext = kid(x, 'a:ext'), on = (v: string | undefined) => v === '1' || v === 'true';
  return x && { x: +(off?.a.x ?? 0) / EMU, y: +(off?.a.y ?? 0) / EMU, w: +(ext?.a.cx ?? 0) / EMU, h: +(ext?.a.cy ?? 0) / EMU, turn: +(x.a.rot ?? 0) / 60000, flip: [on(x.a.flipH), on(x.a.flipV)] };
}

/** The shapes in a `wps:wsp`, a `wpg:wgp` or a `wpc:wpc`, one over the other. `w`, `h`: the size Word gives the whole. */
/** Words this converter wrote as a box of Word (drawn.ts): its name says of them what the box cannot. */
export const LABEL = 'PageHTML text ';
type Placed = Label & { at: [number, number]; turn: number };
/** What the name of such a box says; none where it would be longer than Word can save: from 255 letters on it writes a group whose XML is not closed. */
export function labelName(l: Placed): string | undefined {
  const name = `${LABEL}${[l.anchor, l.size, ...l.at, l.turn, ...(l.on ? [l.on.at, l.on.art ?? '-', l.on.d] : [])].join(' ')}`;
  return name.length < 255 && !/["<&]/.test(name) ? name : undefined;
}
const unesc = (t: string) => t.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
/** The words and the look of what is in the box, as they may have been changed in Word; nothing for more than one paragraph. */
function labelBack(pr: X | undefined, box: string): Placed | undefined {
  if (!pr?.a.name?.startsWith(LABEL)) return undefined;
  const name = pr.a.name.slice(LABEL.length);
  // Files written before the name was short have all of it there.
  if (name.startsWith('%7B')) try { return JSON.parse(decodeURIComponent(name)) as Placed; } catch { return undefined; }
  const m = name.match(/^(start|middle|end) ([\d.]+) (-?[\d.]+) (-?[\d.]+) (-?[\d.]+)(?: ([\d.]+) (arch|valley|wave|circle|-) (.+))?$/), ps = box.match(/<w:p[ >][\s\S]*?<\/w:p>/g)?.filter((p) => /<w:t[ >]/.test(p)) ?? [];
  if (!m || ps.length !== 1) return undefined;
  const r = ps[0].match(/<w:r[ >][\s\S]*?<w:rPr>([\s\S]*?)<\/w:rPr>/)?.[1] ?? '', on = (k: string, x = r) => new RegExp(`<w:${k}(?:| w:val="(?:1|true|on)")/>`).test(x), rtl = on('bidi', ps[0]), half = +(r.match(rtl ? /<w:szCs w:val="(\d+)"/ : /<w:sz w:val="(\d+)"/)?.[1] ?? 0), size = +m[2], family = r.match(rtl ? /<w:rFonts [^>]*w:cs="([^"]+)"/ : /<w:rFonts [^>]*w:ascii="([^"]+)"/)?.[1];
  return {
    text: unesc([...ps[0].matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((t) => t[1]).join('')), size: half && half !== halfPoints(size) ? half / 2 : size, color: `#${(r.match(/<w:color [^>]*w:val="([\da-fA-F]{6})"/)?.[1] ?? '000000').toLowerCase()}`,
    bold: on(rtl ? 'bCs' : 'b'), italic: on(rtl ? 'iCs' : 'i'), ...(family ? { family: unesc(family) } : {}), anchor: m[1] as Label['anchor'], rtl, ...(m[8] ? { on: { d: m[8], at: +m[6], ...(m[7] === '-' ? {} : { art: m[7] as ArtKind }) } } : {}), at: [+m[3], +m[4]], turn: +m[5],
  };
}
/** A size in points as Word writes it. */
export const halfPoints = (size: number) => Math.max(2, Math.round(size * 2));
const BENDS: [RegExp, ArtKind][] = [[/^text(ArchUp|CurveUp|CanUp|DeflateBottom)$/, 'arch'], [/^text(ArchDown|CurveDown|CanDown|DeflateTop)$/, 'valley'], [/^text(Wave\d|DoubleWave1)$/, 'wave'], [/^text(Circle|RingInside|RingOutside|Button)$/, 'circle']];
/** A line of words Word bends, on a path of its own in its box; nothing for a shape that stretches the letters themselves. */
function bentLabel(i: Item, warp: string): Item | undefined {
  const art = BENDS.find(([re]) => re.test(warp))?.[1], { xml, inset, color } = i.text!, ps = xml.match(/<w:p[ >][\s\S]*?<\/w:p>/g)?.filter((p) => /<w:t[ >]/.test(p)) ?? [];
  if (!art || ps.length !== 1 || /<w:tbl>|<w:drawing|<w:pict/.test(xml)) return undefined;
  const p = ps[0], text = unesc([...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((m) => m[1]).join('')).replace(/\s+/g, ' ').trim(), r = p.match(/<w:r[ >][\s\S]*?<w:rPr>([\s\S]*?)<\/w:rPr>/)?.[1] ?? '';
  if (!text) return undefined;
  const on = (k: string) => new RegExp(`<w:${k}(?:/| w:val="(?:1|true|on)"/)>`).test(r), rtl = /<w:bidi\/>/.test(p) || /[\u0590-\u08ff]/.test(text), want = +(r.match(rtl ? /<w:szCs w:val="(\d+)"/ : /<w:sz w:val="(\d+)"/)?.[1] ?? r.match(/<w:sz(?:Cs)? w:val="(\d+)"/)?.[1] ?? 22) / 2, hex = r.match(/<w:color [^>]*w:val="([\da-fA-F]{6})"/)?.[1], family = r.match(rtl ? /<w:rFonts [^>]*w:cs="([^"]+)"/ : /<w:rFonts [^>]*w:ascii="([^"]+)"/)?.[1];
  const w = Math.max(1, i.w - inset[1] - inset[3]), h = Math.max(1, i.h - inset[0] - inset[2]), num = (v: number) => +v.toFixed(2);
  // The letters stand on the line and inside the box, no longer than the line.
  const path = (s: number) => { const a = w / 2 - s, b = Math.max(1, h - s), c = Math.max(1, h / 2 - s); return art === 'arch' ? `M${num(s)} ${num(h)}A${num(a)} ${num(b)} 0 0 1 ${num(w - s)} ${num(h)}` : art === 'valley' ? `M0 0A${num(w / 2)} ${num(h)} 0 0 0 ${num(w)} 0` : art === 'circle' ? `M${num(w / 2)} ${num(h - s)}A${num(a)} ${num(c)} 0 0 1 ${num(w / 2)} ${num(s)}A${num(a)} ${num(c)} 0 0 1 ${num(w / 2)} ${num(h - s)}` : `M0 ${num((h + s) / 2)}C${num(w * 0.18)} ${num((h + s) / 2 - h * 0.35)} ${num(w * 0.32)} ${num((h + s) / 2 - h * 0.35)} ${num(w / 2)} ${num((h + s) / 2)}S${num(w * 0.82)} ${num((h + s) / 2 + h * 0.35)} ${num(w)} ${num((h + s) / 2)}`; };
  let size = Math.min(want, w / 3, h * 0.8);
  while (size > 4 && textWidth(text, size, on('b')) > pathWalk(pathSteps(path(size))).length) size *= 0.95;
  return { x: i.x + inset[3], y: i.y + inset[0], w: 0, h: 0, turn: 0, flip: [false, false], adjust: {}, label: { text, size: num(size), color: hex ? `#${hex.toLowerCase()}` : color ?? '#000000', bold: on(rtl ? 'bCs' : 'b'), italic: on(rtl ? 'iCs' : 'i'), ...(family ? { family } : {}), anchor: 'middle', rtl, on: { d: path(size), at: 0.5, art } } };
}
const BLANK = '<w:p/>';
/**
 * What in a group is no shape: a chart, a diagram, ink. `frame` draws one, by its element and its size; undefined: it cannot.
 * `missing`: what was left out, and `stood`: how many had their saved picture taken in place of them.
 */
export interface Others { frame(x: X, w: number, h: number): Item[] | undefined; missing: ('chart' | 'diagram' | 'ink' | 'other')[]; stood: number }
const kindOf = (x: X): Others['missing'][number] => (deep(x, 'c:chart') || deep(x, 'cx:chart') ? 'chart' : deep(x, 'dgm:relIds') ? 'diagram' : /contentPart$/.test(x.name) ? 'ink' : 'other');
export function readDrawing(root: X, xml: string, w: number, h: number, theme: Paints, others: Others = { frame: () => undefined, missing: [], stood: 0 }): Item[] {
  const out: Item[] = [];
  const shapeOf = (x: X, move: Move) => {
    const pic = x.name === 'pic:pic', pr = kid(x, pic ? 'pic:spPr' : 'wps:spPr'), own = xfrm(kid(pr, 'a:xfrm')) ?? { x: 0, y: 0, w, h, turn: 0, flip: [false, false] as [boolean, boolean] };
    const [X0, Y0, W, H] = move(own.x, own.y, own.w, own.h), words = kid(kid(x, 'wps:txbx'), 'w:txbxContent'), ours = labelBack(kid(x, 'wps:cNvPr'), words ? xml.slice(words.in, words.out) : ''), style = kid(x, 'wps:style'), geom = kid(pr, 'a:prstGeom'), custom = kid(pr, 'a:custGeom');
    const i: Item = { x: X0, y: Y0, w: W, h: H, turn: ((own.turn % 360) + 360) % 360, flip: own.flip, adjust: {} };
    if (geom) i.shape = geom.a.prst;
    for (const g of kid(geom, 'a:avLst')?.kids ?? []) { const v = g.a.fmla?.match(/^val (-?\d+)/)?.[1]; if (v !== undefined) i.adjust[g.a.name] = +v; }
    if (custom) i.path = customPaths(custom, W, H);
    const solid = colorIn(kid(pr, 'a:solidFill'), theme), stops = kid(kid(pr, 'a:gradFill'), 'a:gsLst')?.kids, ref = kid(style, 'a:fillRef');
    const fill = solid ?? (stops ? colorIn(stops[stops.length >> 1], theme) : undefined) ?? colorIn(kid(kid(pr, 'a:pattFill'), 'a:bgClr'), theme) ?? (!pr?.kids.some((k) => /^a:(no|solid|grad|patt|blip|grp)Fill$/.test(k.name)) && +(ref?.a.idx ?? 0) > 0 ? colorIn(ref, theme) : undefined);
    if (fill && fill.opacity > 0 && !pic) i.fill = fill;
    const blip = pic ? kid(kid(x, 'pic:blipFill'), 'a:blip') : kid(kid(pr, 'a:blipFill'), 'a:blip'), src = pic ? kid(kid(x, 'pic:blipFill'), 'a:srcRect') : undefined;
    if (blip) { i.picture = blip.a['r:embed']; if (src) { const c = ['t', 'r', 'b', 'l'].map((k) => Math.max(0, +(src.a[k] ?? 0)) / 100000); if (c.some((v) => v) && c[0] + c[2] < 1 && c[1] + c[3] < 1) i.crop = c; } }
    const ln = kid(pr, 'a:ln'), lnRef = kid(style, 'a:lnRef'), idx = +(lnRef?.a.idx ?? 0);
    const color = kid(ln, 'a:noFill') ? undefined : colorIn(kid(ln, 'a:solidFill'), theme) ?? (idx > 0 ? colorIn(lnRef, theme) : undefined);
    if (color) {
      const dash = DASHES[kid(ln, 'a:prstDash')?.a.val ?? ''] ?? kid(ln, 'a:custDash')?.kids.flatMap((d) => [+(d.a.d ?? 100000) / 100000, +(d.a.sp ?? 100000) / 100000]), end = (k: string) => { const t = kid(ln, k)?.a.type; return t && t !== 'none' ? t : undefined; };
      i.pen = { ...color, width: ln?.a.w !== undefined ? +ln.a.w / EMU : [0.75, 0.5, 1, 1.5][idx] ?? 0.75, ...(dash ? { dash } : {}), ...(ln?.a.cap === 'rnd' ? { cap: 'round' as const } : {}), ...(kid(ln, 'a:round') ? { join: 'round' as const } : {}), ...(end('a:headEnd') ? { from: end('a:headEnd') } : {}), ...(end('a:tailEnd') ? { to: end('a:tailEnd') } : {}) };
    }
    const box = kid(kid(x, 'wps:txbx'), 'w:txbxContent'), body = kid(x, 'wps:bodyPr');
    // Its words start where they did, which its box, turned about its middle, was put for.
    if (ours) { const { at, turn, ...l } = ours; out.push({ x: X0 + at[0] * 0.75, y: Y0 + at[1] * 0.75, w: 0, h: 0, turn, flip: [false, false], adjust: {}, label: l }); return; }
    const holds = kid(x, 'wps:txbx'), goes = kid(x, 'wps:linkedTxbx');
    if (goes || box && /<w:t[ >]|<w:drawing|<w:pict|<w:tab\/>|<w:instrText|<w:tbl>|<w:sym /.test(xml.slice(box.in, box.out))) {
      const ins = (k: string, or: number) => +(body?.a[k] ?? or) / EMU, side = body?.a.vert, said = colorIn(kid(style, 'a:fontRef'), theme);
      i.text = { ...(goes ? { link: { of: goes.a.id ?? '', seq: +(goes.a.seq ?? 1) } } : holds?.a.id !== undefined ? { link: { of: holds.a.id, seq: 0 } } : {}), xml: goes || !box ? BLANK : xml.slice(box.in, box.out), inset: [ins('tIns', 45720), ins('rIns', 91440), ins('bIns', 45720), ins('lIns', 91440)], at: body?.a.anchor === 'ctr' ? 'center' : body?.a.anchor === 'b' ? 'end' : 'start', ...(said && said.color !== '#000000' ? { color: said.color } : {}), ...(kid(body, 'a:spAutoFit') ? { grows: true as const } : {}), ...(side === 'vert' || side === 'eaVert' ? { sideways: 90 } : side === 'vert270' ? { sideways: 270 } : {}) };
    }
    const warp = kid(body, 'a:prstTxWarp')?.a.prst, bend = i.text && warp && warp !== 'textNoShape' ? bentLabel(i, warp) : undefined;
    if (warp && warp !== 'textNoShape' && !bend) i.warp = true;
    if (bend) { if (i.fill || i.pen) out.push({ ...i, text: undefined }); out.push(bend); return; }
    out.push(i);
  };
  const walk = (x: X, move: Move) => {
    for (const k of x.kids) {
      if (k.name === 'wps:wsp' || k.name === 'pic:pic') shapeOf(k, move);
      else if (k.name === 'wpg:grpSp' || k.name === 'wpg:wgp') group(k, move);
      else if (k.name === 'wpg:graphicFrame' || k.name === 'wpc:graphicFrame') {
        const own = xfrm(kid(k, 'wpg:xfrm') ?? kid(k, 'wpc:xfrm')), [X0, Y0, W, H] = own ? move(own.x, own.y, own.w, own.h) : [0, 0, w, h], got = others.frame(k, W, H);
        if (got?.length) { for (const i of got) { i.x += X0; i.y += Y0; } out.push(...got); } else others.missing.push(kindOf(k));
      } else if (/:contentPart$/.test(k.name)) others.missing.push('ink');
      else if (k.name === 'mc:AlternateContent') {
        // One of the two, never both: what Word reads today, and what it saved for others when that is not drawn here.
        const had = out.length, gone = others.missing.length, choice = kid(k, 'mc:Choice'), old = kid(k, 'mc:Fallback');
        if (choice) walk(choice, move);
        if (old && (out.length === had || others.missing.length > gone)) {
          const first = out.splice(had), lost = others.missing.splice(gone);
          walk(old, move);
          if (out.length > had && others.missing.length === gone) others.stood++;
          else { out.splice(had, Infinity, ...first); others.missing.splice(gone, Infinity, ...lost); }
        }
      }
    }
  };
  const group = (g: X, move: Move, whole = false) => {
    const f = kid(kid(g, 'wpg:grpSpPr'), 'a:xfrm'), own = xfrm(f), co = kid(f, 'a:chOff'), ce = kid(f, 'a:chExt');
    if (!own || !ce) return walk(g, move);
    const [X0, Y0, W, H] = whole ? [0, 0, w, h] : move(own.x, own.y, own.w, own.h), cx = +(co?.a.x ?? 0) / EMU, cy = +(co?.a.y ?? 0) / EMU, kx = W / (+ce.a.cx / EMU || 1), ky = H / (+ce.a.cy / EMU || 1);
    walk(g, (x, y, ww, hh) => [X0 + (x - cx) * kx, Y0 + (y - cy) * ky, ww * kx, hh * ky]);
  };
  const same: Move = (x, y, ww, hh) => [x, y, ww, hh];
  if (root.name === 'wps:wsp') shapeOf(root, () => [0, 0, w, h]);
  else if (root.name === 'wpg:wgp') group(root, same, true);
  else walk(root, same);
  return out;
}

// ---- VML --------------------------------------------------------------------------------

const UNIT: Record<string, number> = { pt: 1, in: 72, pc: 12, cm: 72 / 2.54, mm: 72 / 25.4, px: 0.75, emu: 1 / EMU };
/** A VML length in points; with no unit, `scale` points each. */
export const vmlLength = (v: string | undefined, scale: number): number | undefined => { const m = /^\s*(-?[\d.]+)([a-z]*)/.exec(v ?? ''); return m ? +m[1] * (m[2] ? UNIT[m[2]] ?? 1 : scale) : undefined; };
export const vmlStyle = (x: X): Record<string, string> => Object.fromEntries((x.a.style ?? '').split(';').map((d) => { const i = d.indexOf(':'); return [d.slice(0, i).trim().toLowerCase(), d.slice(i + 1).trim()]; }).filter((d) => d[0]));
const vmlColor = (v: string | undefined): string | undefined => { const t = (v ?? '').trim().replace(/\s*\[.*$/, '').toLowerCase(), h = NAMES[t] ?? (t.startsWith('#') ? t.slice(1) : ''); return h.length === 3 ? `#${[...h].map((c) => c + c).join('')}` : /^[\da-f]{6}$/.test(h) ? `#${h}` : undefined; };
const share = (v: string | undefined) => { const m = /^([\d.]+)(f|%)?$/.exec(v ?? ''); return m ? +m[1] / (m[2] === 'f' ? 65536 : m[2] === '%' ? 100 : 1) : 1; };
const TYPES: Record<string, string> = { 1: 'rect', 2: 'roundRect', 3: 'ellipse', 4: 'diamond', 5: 'triangle', 6: 'rtTriangle', 7: 'parallelogram', 8: 'vmlTrapezoid', 9: 'hexagon', 10: 'octagon', 11: 'plus', 12: 'star5', 13: 'rightArrow', 15: 'homePlate', 19: 'arc', 20: 'line', 22: 'can', 32: 'straightConnector1', 33: 'bentConnector2', 34: 'bentConnector3', 38: 'curvedConnector3', 55: 'chevron', 61: 'wedgeRectCallout', 62: 'wedgeRoundRectCallout', 63: 'wedgeEllipseCallout', 64: 'wave', 66: 'leftArrow', 67: 'downArrow', 68: 'upArrow', 69: 'leftRightArrow', 70: 'upDownArrow', 75: 'rect', 85: 'leftBracket', 86: 'rightBracket', 87: 'leftBrace', 88: 'rightBrace', 109: 'rect', 110: 'diamond', 116: 'flowChartTerminator', 120: 'ellipse', 176: 'roundRect', 185: 'bracketPair', 188: 'doubleWave', 202: 'rect' };

/** A VML path (`m0,0l10,0xe`) as an SVG one, `kx` and `ky` points to its unit; undefined when it needs a formula. */
function vmlPath(p: string, kx: number, ky: number, ox: number, oy: number): Path[] | undefined {
  if (/@/.test(p)) return undefined;
  let d = '', cx = 0, cy = 0, closed = false, fails = false;
  for (const [, op, rest] of p.matchAll(/(m|l|c|x|e|t|r|v|nf|ns|qx|qy|a[elrt]|w[ar])([^a-z]*)/g)) {
    // A place left empty is 0.
    const v = rest.trim() === '' ? [] : rest.trim().split(/\s*,\s*|\s+/).map((s) => +s || 0), pt = (i: number, rel = false) => { const x = (rel ? cx : 0) + (v[i] ?? 0), y = (rel ? cy : 0) + (v[i + 1] ?? 0); return [x, y] as const; }, say = (q: readonly [number, number]) => `${n((q[0] - ox) * kx)} ${n((q[1] - oy) * ky)}`;
    if (op === 'x') { d += 'Z'; closed = true; }
    else if (op === 'm' || op === 't') { const q = pt(0, op === 't'); d += `M${say(q)}`; [cx, cy] = q; }
    else if (op === 'l' || op === 'r') for (let i = 0; i + 1 < v.length || i === 0; i += 2) { const q = pt(i, op === 'r'); d += `L${say(q)}`; [cx, cy] = q; }
    else if (op === 'c' || op === 'v') for (let i = 0; i + 5 < v.length; i += 6) { const q = [pt(i, op === 'v'), pt(i + 2, op === 'v'), pt(i + 4, op === 'v')]; d += `C${q.map(say).join(' ')}`; [cx, cy] = q[2]; }
    else if (op === 'qx' || op === 'qy') for (let i = 0, x = op === 'qx'; i + 1 < v.length; i += 2, x = !x) { const q = pt(i), c = x ? [q[0], cy] as const : [cx, q[1]] as const; d += `Q${say(c)} ${say(q)}`; [cx, cy] = q; }
    else if (/^[aw]/.test(op)) fails = true;
  }
  return fails || !d ? undefined : [{ d, ...(closed ? {} : { open: true }) }];
}

/** The shapes of a VML element. `types`: its document's shape types, by id. */
export function readVml(root: X, xml: string, types: Map<string, X>, after: Set<string> = new Set()): { items: Item[]; w: number; h: number } | undefined {
  const out: Item[] = [], on = (v: string | undefined, or: boolean) => (v === undefined ? or : /^(t|true|on|1)$/i.test(v));
  const sizeOf = (x: X) => { const s = vmlStyle(x), of = (k: string) => vmlLength(s[k], 1) ?? 0; return { x: of('left'), y: of('top'), w: of('width'), h: of('height'), s }; };
  const pair = (v: string | undefined) => (v ?? '').split(',').map((q) => q.trim());
  const shape = (x: X, move: Move, top = false) => {
    const { s, ...at } = sizeOf(x), type = types.get((x.a.type ?? '').replace(/^#/, '')), num = (x.a.type ?? '').match(/_t(\d+)$/)?.[1], textpath = kid(x, 'v:textpath');
    const it: Item = { x: 0, y: 0, w: at.w, h: at.h, turn: 0, flip: [/x/.test(s.flip ?? ''), /y/.test(s.flip ?? '')], adjust: {} };
    if (x.name === 'v:line') {
      const [a, b] = [pair(x.a.from), pair(x.a.to)].map((p) => [vmlLength(p[0], 1) ?? 0, vmlLength(p[1], 1) ?? 0]);
      Object.assign(it, { shape: 'line', flip: [b[0] < a[0], b[1] < a[1]] });
      at.x = Math.min(a[0], b[0]); at.y = Math.min(a[1], b[1]); at.w = Math.abs(a[0] - b[0]); at.h = Math.abs(a[1] - b[1]);
    } else it.shape = x.name === 'v:oval' ? 'ellipse' : x.name === 'v:roundrect' ? 'roundRect' : x.name === 'v:rect' ? 'rect' : TYPES[num ?? ''] ?? (num ? `vml${num}` : 'rect');
    [it.x, it.y, it.w, it.h] = top && x.name !== 'v:line' ? [0, 0, at.w, at.h] : move(at.x, at.y, at.w, at.h);
    if (x.name === 'v:roundrect') it.adjust.adj = share(x.a.arcsize ?? '0.2') * 100000;
    const turn = s.rotation && (/fd$/.test(s.rotation) ? parseFloat(s.rotation) / 65536 : parseFloat(s.rotation));
    if (turn) it.turn = ((turn % 360) + 360) % 360;
    const path = x.a.path ?? (num && TYPES[num] ? undefined : type?.a.path), units = pair(x.a.coordsize ?? type?.a.coordsize ?? '1000,1000').map(Number), origin = pair(x.a.coordorigin ?? '0,0').map(Number);
    if (path && x.name === 'v:shape' && !textpath) { const own = vmlPath(path, it.w / (units[0] || 1000), it.h / (units[1] || 1000), origin[0] || 0, origin[1] || 0); if (own) it.path = own; }
    const fill = kid(x, 'v:fill'), stroke = kid(x, 'v:stroke'), plain = num === '75' || LINE.has(it.shape ?? '');
    if (on(fill?.a.on ?? x.a.filled ?? type?.a.filled, !plain)) it.fill = { color: vmlColor(x.a.fillcolor ?? type?.a.fillcolor) ?? '#ffffff', opacity: share(fill?.a.opacity) };
    if (on(stroke?.a.on ?? x.a.stroked ?? type?.a.stroked, num !== '75' && !(num === undefined && kid(x, 'v:imagedata')))) {
      const dash = DASHES[(stroke?.a.dashstyle ?? '').toLowerCase()], end = (k: string) => { const t = stroke?.a[k]; return t && t !== 'none' ? ({ block: 'triangle', classic: 'stealth', open: 'arrow' } as Record<string, string>)[t] ?? t : undefined; };
      it.pen = { color: vmlColor(x.a.strokecolor ?? type?.a.strokecolor) ?? '#000000', opacity: share(stroke?.a.opacity), width: vmlLength(x.a.strokeweight ?? type?.a.strokeweight, 1 / EMU) ?? 0.75, ...(dash ? { dash } : {}), ...(end('startarrow') ? { from: end('startarrow') } : {}), ...(end('endarrow') ? { to: end('endarrow') } : {}) };
    }
    const img = kid(x, 'v:imagedata');
    if (img) { it.picture = img.a['r:id'] ?? img.a['r:embed']; delete it.fill; const c = ['croptop', 'cropright', 'cropbottom', 'cropleft'].map((k) => (img.a[k] ? Math.max(0, share(img.a[k])) : 0)); if (c.some((v) => v > 0) && c[0] + c[2] < 1 && c[1] + c[3] < 1) it.crop = c; }
    const box = kid(x, 'v:textbox'), content = kid(box, 'w:txbxContent');
    const next = box && vmlStyle(box)['mso-next-textbox']?.replace(/^#/, ''), full = !!content && /<w:t[ >]|<w:drawing|<w:pict|<w:tab\/>|<w:instrText|<w:tbl>|<w:sym /.test(xml.slice(content.in, content.out)), one = next !== x.a.id && (!!next || after.has(x.a.id ?? ''));
    if (full || one) {
      const inset = pair(box!.a.inset), of = (k: number, or: number) => (inset[k] ? vmlLength(inset[k], 1 / EMU) ?? or : or), side = vmlStyle(box!), middle = s['v-text-anchor'];
      it.text = { ...(one ? { link: { id: x.a.id ?? '', ...(next ? { next } : {}) } } : {}), xml: full ? xml.slice(content!.in, content!.out) : BLANK, inset: [of(1, 3.6), of(2, 7.2), of(3, 3.6), of(0, 7.2)], at: /^middle/.test(middle ?? '') ? 'center' : /^bottom/.test(middle ?? '') ? 'end' : 'start', ...(side['mso-fit-shape-to-text'] === 't' ? { grows: true as const } : {}), ...(side['layout-flow'] === 'vertical' ? { sideways: side['mso-layout-flow-alt'] === 'bottom-to-top' ? 270 : 90 } : {}) };
    }
    if (textpath?.a.string) { it.text = wordArt(textpath, it); it.shape = 'rect'; delete it.fill; delete it.pen; }
    out.push(it);
  };
  const walk = (g: X, move: Move) => { for (const k of g.kids) if (k.name === 'v:group') group(k, move); else if (/^v:(shape|rect|roundrect|oval|line)$/.test(k.name)) shape(k, move); };
  const group = (g: X, move: Move | null): { w: number; h: number } => {
    const at = sizeOf(g), [X0, Y0, W, H] = move ? move(at.x, at.y, at.w, at.h) : [0, 0, at.w, at.h], units = pair(g.a.coordsize ?? '1000,1000').map(Number), o = pair(g.a.coordorigin ?? '0,0').map(Number), kx = W / (units[0] || 1000), ky = H / (units[1] || 1000);
    walk(g, (x, y, w, h) => [X0 + (x - (o[0] || 0)) * kx, Y0 + (y - (o[1] || 0)) * ky, w * kx, h * ky]);
    return { w: W, h: H };
  };
  if (root.name === 'v:group') { const size = group(root, null); return size.w && size.h ? { items: out, ...size } : undefined; }
  shape(root, (x, y, w, h) => [x, y, w, h], true);
  const i = out[0], line = root.name === 'v:line', size = { w: i.w, h: i.h };
  if (line) { i.x = 0; i.y = 0; }
  return size.w || size.h ? { items: out, ...size } : undefined;
}

/** Letters stretched to a shape (WordArt; Word's watermarks): text in the size that fills its box. */
function wordArt(t: X, i: Item): Item['text'] {
  const said = t.a.string.replace(/&#x?[\da-f]+;/gi, ' '), font = /font-family:\s*(?:&quot;|["'])?([^;"'&]+)/.exec(t.a.style ?? '')?.[1] ?? 'Arial', rtl = /[\u0590-\u06ff]/.test(said), bold = /font-weight:\s*bold/.test(t.a.style ?? '');
  const wide = [...said].reduce((s, c) => s + (/[A-Z]/.test(c) ? 0.68 : /[a-z]/.test(c) ? 0.52 : /\s/.test(c) ? 0.27 : 0.56), 0), size = Math.max(4, Math.min(i.w / Math.max(0.5, wide), i.h * 1.25)), color = overWhite(i.fill?.color ?? '#000000', i.fill?.opacity ?? 1).slice(1);
  const run = `<w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:cs="${font}"/>${bold ? '<w:b/><w:bCs/>' : ''}<w:color w:val="${color}"/><w:sz w:val="${Math.round(size * 2)}"/><w:szCs w:val="${Math.round(size * 2)}"/>${rtl ? '<w:rtl/>' : ''}</w:rPr>`;
  return { xml: `<w:p><w:pPr>${rtl ? '<w:bidi/>' : ''}<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:jc w:val="center"/></w:pPr><w:r>${run}<w:t xml:space="preserve">${said}</w:t></w:r></w:p>`, inset: [0, 0, 0, 0], at: 'center', grows: true };
}
