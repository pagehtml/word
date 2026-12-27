// Word's charts and SmartArt as drawings, for looking only: what they show is worked out
// here from the values Word keeps in the file, and the numbers themselves stay out of the document.
import { say } from '../../document/src/words';
import { bodyFont, colorIn, deep, kid, type Item, type Label, type Paints, type Pen, type X } from './shapes';

const n = (v: number) => `${+v.toFixed(2)}`;
const NARROW = /[ilj.,:;'|!Iוןזי׳״()[\]\s-]/, WIDE = /[MWmw@%שםטמ]/, CAPS = /[A-Z]/;
/** About how wide a line of text is: the converter has no fonts, and the layout draws it with the real ones. */
export const textWidth = (t: string, size: number, bold = false) => [...t].reduce((a, c) => a + (NARROW.test(c) ? 0.3 : WIDE.test(c) ? 0.8 : CAPS.test(c) ? 0.66 : 0.53), 0) * size * (bold ? 1.06 : 1);
const unesc = (t: string) => t.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&#(x?)([0-9a-f]+);/gi, (_a, x: string, d: string) => String.fromCodePoint(parseInt(d, x ? 16 : 10))).replace(/&amp;/g, '&');
/** The side a line starts at, by its first letter. */
export const isRtl = (t: string) => /^[^\p{L}]*[\u0590-\u08ff]/u.test(t);

interface Font { size: number; color: string; bold: boolean; italic: boolean; family?: string }
/** The look of text by its `a:defRPr` or `a:rPr`, on top of another. */
function fontOf(pr: X | undefined, base: Font, theme: Paints): Font {
  const c = colorIn(kid(pr, 'a:solidFill'), theme), f = (k: string) => { const t = kid(pr, k)?.a.typeface; return t && !/^\+/.test(t) ? t : undefined; }, family = f('a:latin') ?? f('a:cs') ?? base.family;
  return { size: pr?.a.sz ? +pr.a.sz / 100 : base.size, color: c?.color ?? base.color, bold: pr?.a.b !== undefined ? /^(1|true)$/.test(pr.a.b) : base.bold, italic: pr?.a.i !== undefined ? /^(1|true)$/.test(pr.a.i) : base.italic, ...(family ? { family } : {}) };
}
const label = (text: string, x: number, y: number, f: Font, anchor: Label['anchor'] = 'start', turn = 0): Item => ({ x, y, w: 0, h: 0, turn, flip: [false, false], adjust: {}, label: { text, size: f.size, color: f.color, bold: f.bold, italic: f.italic, ...(f.family ? { family: f.family } : {}), anchor, rtl: isRtl(text) } });
/** Words put in lines of a width. */
function wrap(t: string, size: number, bold: boolean, width: number): string[] {
  const out: string[] = [];
  for (const w of t.split(/\s+/).filter(Boolean)) { const l = out.length ? `${out[out.length - 1]} ${w}` : w; if (out.length && textWidth(l, size, bold) <= width) out[out.length - 1] = l; else out.push(w); }
  return out;
}
const lineAt = (x1: number, y1: number, x2: number, y2: number, pen: Pen): Item => ({ x: Math.min(x1, x2), y: Math.min(y1, y2), w: Math.abs(x2 - x1), h: Math.abs(y2 - y1), turn: 0, flip: [x2 < x1, y2 < y1], shape: 'line', adjust: {}, pen });
const path = (d: string, look: { fill?: Item['fill']; pen?: Pen }, open = false): Item => ({ x: 0, y: 0, w: 0, h: 0, turn: 0, flip: [false, false], adjust: {}, path: [{ d, ...(open ? { open: true } : {}) }], ...look });
const rect = (x: number, y: number, w: number, h: number, look: { fill?: Item['fill']; pen?: Pen }): Item => ({ x, y, w, h, turn: 0, flip: [false, false], adjust: {}, shape: 'rect', ...look });

/** A number as a format of Excel shows it, by the parts of it that are common. */
export function formatted(v: number, code = 'General'): string {
  const f = code.split(';')[v < 0 && code.includes(';') ? 1 : 0].replace(/\[[^\]]*\]|_.|\*./g, ''), own = v < 0 && code.includes(';') ? -v : v;
  if (/[ymd]/i.test(f.replace(/"[^"]*"/g, '')) && !/[#0]/.test(f)) {
    const d = new Date(Math.round((v - 25569) * 86400000)), two = (x: number) => String(x).padStart(2, '0'), M = 'Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec'.split(' ');
    return f.replace(/"([^"]*)"|\\(.)/g, '$1$2').replace(/yyyy|yy|mmmm|mmm|mm|m|dd|d/gi, (k) => ({ yyyy: String(d.getUTCFullYear()), yy: two(d.getUTCFullYear() % 100), mmmm: M[d.getUTCMonth()], mmm: M[d.getUTCMonth()], mm: two(d.getUTCMonth() + 1), m: String(d.getUTCMonth() + 1), dd: two(d.getUTCDate()), d: String(d.getUTCDate()) })[k.toLowerCase()]!);
  }
  if (!/[0#]/.test(f)) return String(+v.toPrecision(10));
  const sci = /\.?([0#]*)E([+-])(0+)/i.exec(f);
  if (sci) { const [m, e] = own.toExponential(/\.[0#]*E/i.test(f) ? sci[1].length : 0).split('e'), p = Math.abs(+e); return `${m}E${+e < 0 ? '-' : sci[2] === '+' ? '+' : ''}${String(p).padStart(sci[3].length, '0')}`; }
  const pct = f.includes('%'), x = pct ? own * 100 : own, places = /\.([0#]+)/.exec(f)?.[1] ?? '', s = x.toFixed(places.length).replace(/(\.\d*?)0+$/, (t, k: string) => { const keep = places.replace(/#+$/, '').length; const cut = t.slice(0, Math.max(k.length, keep + 1)); return cut === '.' ? '' : cut; });
  const [a, b] = s.split('.'), whole = /,/.test(f) ? a.replace(/\B(?=(\d{3})+$)/g, ',') : a;
  return f.replace(/"([^"]*)"|\\(.)/g, '$1$2').replace(/[#0,]*[#0](?:\.[#0]+)?%?|%/, () => `${whole}${b ? `.${b}` : ''}${pct ? '%' : ''}`);
}

interface Series { name: string; cats: string[]; vals: (number | undefined)[]; xs?: (number | undefined)[]; sizes?: (number | undefined)[]; at: number; x: X; format?: string }
interface Axis { x: X; id: string; cross: string; min: number; max: number; step: number; gone: boolean; back: boolean; font: Font; format: string; log?: number }

/** A chart, `w` by `h` points. `xml`: the text its tree was read from. Null: of a kind that is not drawn. */
export function chartItems(root: X, xml: string, w: number, h: number, theme: Paints, lose: (what: string) => void): Item[] | null {
  const space = kid(root, 'c:chartSpace'), chart = kid(space, 'c:chart'), plot = kid(chart, 'c:plotArea');
  if (!plot) return null;
  const val = (p: X | undefined, k: string) => kid(p, k)?.a.val, on = (p: X | undefined, k: string) => { const q = kid(p, k); return !!q && !/^(0|false)$/.test(q.a.val ?? '1'); };
  const words = (p: X | undefined): string => (p?.kids ?? []).map((k) => (k.name === 'a:t' || k.name === 'c:v' ? unesc(xml.slice(k.in, k.out)) : k.name === 'a:br' ? '\n' : words(k))).join('');
  const base = fontOf(deep(kid(space, 'c:txPr'), 'a:defRPr'), { size: 10, color: theme.color('tx1') ? `#${theme.color('tx1')}` : '#000000', bold: false, italic: false, family: bodyFont(theme) }, theme);
  const fontIn = (p: X | undefined, more: Partial<Font> = {}) => fontOf(deep(kid(p, 'c:txPr'), 'a:defRPr'), { ...base, ...more }, theme);
  const points = (p: X | undefined): { at: Map<number, string>; n: number; format?: string } => {
    const cache = deep(p, 'c:numCache') ?? deep(p, 'c:strCache') ?? deep(p, 'c:numLit') ?? deep(p, 'c:strLit') ?? deep(p, 'c:lvl'), at = new Map<number, string>(), f = kid(cache, 'c:formatCode');
    for (const k of cache?.kids ?? []) if (k.name === 'c:pt') at.set(+k.a.idx, words(k));
    return { at, n: +(val(cache, 'c:ptCount') ?? Math.max(-1, ...at.keys()) + 1), ...(f ? { format: unesc(xml.slice(f.in, f.out)) } : {}) };
  };
  const list = (p: X | undefined) => { if (!p) return undefined; const q = points(p); return { ...q, v: Array.from({ length: Math.min(q.n, 5000) }, (_, i) => (q.at.has(i) && q.at.get(i)!.trim() !== '' && Number.isFinite(+q.at.get(i)!) ? +q.at.get(i)! : undefined)) }; };
  const accent = (i: number) => { const c = theme.color(`accent${(i % 6) + 1}`) ?? ['4472c4', 'ed7d31', 'a5a5a5', 'ffc000', '5b9bd5', '70ad47'][i % 6], k = Math.floor(i / 6); return `#${k ? c.match(/../g)!.map((v) => Math.round(parseInt(v, 16) * (k % 2 ? 0.6 : 0.8)).toString(16).padStart(2, '0')).join('') : c.toLowerCase()}`; };
  const penOf = (pr: X | undefined, or: Pen | undefined): Pen | undefined => { const ln = kid(pr, 'a:ln'); if (!ln) return or; if (kid(ln, 'a:noFill')) return undefined; const c = colorIn(kid(ln, 'a:solidFill'), theme), d = kid(ln, 'a:prstDash')?.a.val; if (!c && !or) return undefined; return { color: c?.color ?? or!.color, opacity: c?.opacity ?? 1, width: ln.a.w ? +ln.a.w / 12700 : or?.width ?? 0.75, ...(d && d !== 'solid' ? { dash: /dot/i.test(d) && !/dash/i.test(d) ? [1, 1] : /^sys/.test(d) ? [3, 1] : [4, 3] } : {}), ...(ln.a.cap === 'rnd' ? { cap: 'round' as const, join: 'round' as const } : { join: 'round' as const }) }; };
  const fillOf = (pr: X | undefined, or: string | undefined): Item['fill'] | undefined => { if (kid(pr, 'a:noFill')) return undefined; const g = kid(kid(pr, 'a:gradFill'), 'a:gsLst')?.kids, c = colorIn(kid(pr, 'a:solidFill'), theme) ?? (g ? colorIn(g[g.length >> 1], theme) : undefined) ?? colorIn(kid(kid(pr, 'a:pattFill'), 'a:fgClr'), theme); return c ?? (or ? { color: or, opacity: 1 } : undefined); };

  const groups = plot.kids.filter((k) => /Chart$/.test(k.name)), kind = (g: X) => g.name.slice(2).replace(/3DChart$|Chart$/, '');
  if (!groups.length || groups.some((g) => !/^(bar|line|area|pie|doughnut|scatter|bubble|radar|stock)$/.test(kind(g)))) return null;
  if (groups.some((g) => /3D/.test(g.name))) lose(say('import.chart-3d'));
  const seriesOf = (g: X): Series[] => g.kids.filter((k) => k.name === 'c:ser').map((s, i) => {
    const scatter = /^(scatter|bubble)$/.test(kind(g)), cat = kid(s, scatter ? 'c:xVal' : 'c:cat'), v = list(kid(s, scatter ? 'c:yVal' : 'c:val')), c = cat && points(cat), xs = scatter ? list(cat) : undefined, sizes = list(kid(s, 'c:bubbleSize')), num = !!cat && !!(deep(cat, 'c:numCache') ?? deep(cat, 'c:numLit'));
    return { name: words(kid(s, 'c:tx')), x: s, at: +(val(s, 'c:idx') ?? i), vals: v?.v ?? [], ...(v?.format ? { format: v.format } : {}), cats: c ? Array.from({ length: Math.min(c.n, 5000) }, (_, k) => { const t = c.at.get(k) ?? ''; return num && t && Number.isFinite(+t) ? formatted(+t, c.format) : t; }) : [], ...(xs ? { xs: xs.v.some((q) => q !== undefined) ? xs.v : (v?.v ?? []).map((_, k) => k + 1) } : {}), ...(sizes ? { sizes: sizes.v } : {}) };
  });
  const all = groups.map((g) => ({ g, kind: kind(g), series: seriesOf(g) })), every = all.flatMap((x) => x.series), round = /^(pie|doughnut)$/.test(all[0].kind);
  if (!every.length) return null;
  const items: Item[] = [], sp = kid(space, 'c:spPr'), border = penOf(sp, sp ? undefined : { color: '#d9d9d9', opacity: 1, width: 0.75 }), ground = fillOf(sp, sp ? undefined : '#ffffff');
  if (ground || border) { const b = (border?.width ?? 0) / 2; items.push(rect(b, b, w - 2 * b, h - 2 * b, { ...(ground ? { fill: ground } : {}), ...(border ? { pen: { ...border, join: undefined } } : {}) })); }

  // ---- Its title and its legend, round the plot.
  let L = 8, R = w - 8, T = 8, B = h - 8;
  const manual = (p: X | undefined) => { const m = kid(kid(p, 'c:layout'), 'c:manualLayout'); if (!m) return undefined; const q = (k: string) => { const v = val(m, `c:${k}`); return v === undefined ? undefined : +v; }; return { x: q('x'), y: q('y'), w: q('w'), h: q('h'), inner: val(m, 'c:layoutTarget') === 'inner', edge: val(m, 'c:xMode') === 'edge' }; };
  const title = (t: X | undefined, text: string, f: Font, width: number) => { const lines = text.split('\n').flatMap((x) => wrap(x, f.size, f.bold, width)); return { lines, f, high: lines.length * f.size * 1.2, t }; };
  const tx = kid(chart, 'c:title'), said = tx && (words(kid(tx, 'c:tx')) || (every.length === 1 || round ? every[0].name : ''));
  if (tx && said && !on(chart, 'c:autoTitleDeleted')) {
    const first = deep(kid(tx, 'c:tx'), 'a:r'), f = fontOf(kid(first, 'a:rPr'), fontOf(deep(kid(tx, 'c:tx'), 'a:defRPr'), fontIn(tx, { size: base.size * 1.4 }), theme), theme), t = title(tx, said, f, w * 0.86), m = manual(tx);
    let y = m?.y !== undefined && m.edge ? m.y * h : T;
    const x = m?.x !== undefined && m.edge ? m.x * w + Math.max(...t.lines.map((l) => textWidth(l, f.size, f.bold))) / 2 : w / 2;
    for (const l of t.lines) { items.push(label(l, x, y + f.size * 0.95, f, 'middle')); y += f.size * 1.2; }
    if (!on(tx, 'c:overlay')) T = Math.max(T, Math.min(y, h / 3)) + 6;
  }
  const byPoint = round || (every.length === 1 && on(all[0].g, 'c:varyColors') && /^bar$/.test(all[0].kind)), legend = kid(chart, 'c:legend'), marks: { text: string; draw: (x: number, y: number, f: Font) => Item[] }[] = [];
  const pointPr = (s: Series, i: number) => kid(s.x.kids.find((k) => k.name === 'c:dPt' && val(k, 'c:idx') === String(i)), 'c:spPr');
  const lineLook = (s: Series, k: string) => penOf(kid(s.x, 'c:spPr'), k === 'scatter' && val(all.find((g) => g.series.includes(s))?.g, 'c:scatterStyle') === 'marker' ? undefined : { color: accent(s.at), opacity: 1, width: 2.25, join: 'round', cap: 'round' });
  const SIGNS = ['diamond', 'square', 'triangle', 'x', 'star', 'circle'];
  const markerOf = (s: Series, g: X, k: string) => { const m = kid(s.x, 'c:marker'), sym = val(m, 'c:symbol') ?? (m || (k === 'line' ? on(g, 'c:marker') : k === 'scatter') ? SIGNS[s.at % 6] : 'none'); return sym === 'none' ? undefined : { sym, size: +(val(m, 'c:size') ?? 5), fill: fillOf(kid(m, 'c:spPr'), accent(s.at)), pen: penOf(kid(m, 'c:spPr'), { color: accent(s.at), opacity: 1, width: 0.75 }) }; };
  const sign = (m: NonNullable<ReturnType<typeof markerOf>>, x: number, y: number): Item => {
    const r = m.size / 2, look = { ...(m.fill ? { fill: m.fill } : {}), ...(m.pen ? { pen: m.pen } : {}) }, p = (d: string, open = false) => path(d, look, open);
    if (m.sym === 'square') return rect(x - r, y - r, 2 * r, 2 * r, look);
    if (m.sym === 'diamond') return p(`M${n(x)} ${n(y - r)}L${n(x + r)} ${n(y)}L${n(x)} ${n(y + r)}L${n(x - r)} ${n(y)}Z`);
    if (m.sym === 'triangle') return p(`M${n(x)} ${n(y - r)}L${n(x + r)} ${n(y + r)}L${n(x - r)} ${n(y + r)}Z`);
    if (/^(x|star|plus)$/.test(m.sym)) return p(`${m.sym === 'plus' ? '' : `M${n(x - r)} ${n(y - r)}L${n(x + r)} ${n(y + r)}M${n(x + r)} ${n(y - r)}L${n(x - r)} ${n(y + r)}`}${m.sym === 'x' ? '' : `M${n(x)} ${n(y - r)}L${n(x)} ${n(y + r)}`}${m.sym === 'plus' ? `M${n(x - r)} ${n(y)}L${n(x + r)} ${n(y)}` : ''}`, true);
    if (/^(dash|dot)$/.test(m.sym)) return rect(x - r, y - 0.6, 2 * r, 1.2, look);
    return { ...rect(x - r, y - r, 2 * r, 2 * r, look), shape: 'ellipse' };
  };
  const box = (look: { fill?: Item['fill']; pen?: Pen }) => (x: number, y: number, f: Font) => [rect(x, y - f.size * 0.6, f.size * 0.5, f.size * 0.5, look)];
  const looks = (s: Series, i?: number) => { const own = i === undefined ? undefined : pointPr(s, i), pr = kid(s.x, 'c:spPr'), fill = fillOf(own ?? (byPoint && !fillOf(pr, undefined) ? undefined : pr), accent(byPoint && i !== undefined ? i : s.at)), pen = penOf(own ?? pr, undefined); return { ...(fill ? { fill } : {}), ...(pen ? { pen } : {}) }; };
  if (byPoint) every[0].vals.forEach((_v, i) => marks.push({ text: every[0].cats[i] ?? String(i + 1), draw: box(looks(every[0], i)) }));
  else for (const { g, kind: k, series } of all) for (const s of series) {
    if (/^(line|scatter|stock|radar)$/.test(k) && !(k === 'radar' && val(g, 'c:radarStyle') === 'filled')) { const pen = lineLook(s, k), m = markerOf(s, g, k); marks.push({ text: s.name, draw: (x, y, f) => [...(pen ? [lineAt(x, y - f.size * 0.35, x + 18, y - f.size * 0.35, pen)] : []), ...(m ? [sign(m, x + 9, y - f.size * 0.35)] : [])] }); }
    else marks.push({ text: s.name, draw: box(looks(s)) });
  }
  const gone = new Set(legend?.kids.filter((k) => k.name === 'c:legendEntry' && on(k, 'c:delete')).map((k) => +(val(k, 'c:idx') ?? -1))), shown = marks.filter((m, i) => m.text && !gone.has(i));
  if (legend && shown.length) {
    const f = fontIn(legend), key = all.some((g) => /^(line|scatter|stock|radar)$/.test(g.kind)) ? 22 : f.size * 0.5 + 4, pos = val(legend, 'c:legendPos') ?? 'r', rtl = shown.every((m) => isRtl(m.text) || !/\p{L}/u.test(m.text)) && shown.some((m) => isRtl(m.text)), wide = shown.map((m) => key + textWidth(m.text, f.size, f.bold) + f.size), m = manual(legend), high = f.size * 1.5;
    const put = (i: number, x: number, y: number) => { const e = shown[i], W = wide[i] - f.size; items.push(...e.draw(rtl ? x + W - key + 3 : x, y, f), label(e.text, rtl ? x + W - key : x + key, y, f, isRtl(e.text) === rtl ? 'start' : 'end')); if (rtl !== isRtl(e.text)) { const l = items[items.length - 1]; l.x = rtl ? x : x + key; l.label!.anchor = isRtl(e.text) ? 'end' : 'start'; } };
    if (/^[tb]$/.test(pos)) {
      const rows: number[][] = [[]], room = w - 24;
      shown.forEach((_e, i) => { const r = rows[rows.length - 1]; if (r.length && r.reduce((a, k) => a + wide[k], 0) + wide[i] > room) rows.push([i]); else r.push(i); });
      let y = m?.y !== undefined && m.edge ? m.y * h + f.size : pos === 't' ? T + f.size : B - (rows.length - 1) * high - f.size * 0.35;
      if (pos === 't') T += rows.length * high + 4; else B -= rows.length * high + 4;
      for (const r of rows) { const line = rtl ? [...r].reverse() : r; let x = (w - r.reduce((a, k) => a + wide[k], 0) + f.size) / 2; for (const i of line) { put(i, x, y); x += wide[i]; } y += high; }
    } else {
      const W = Math.min(w * 0.45, Math.max(...wide)), left = pos === 'l', x = left ? L : R - W + f.size, H = shown.length * high;
      let y = (pos === 'tr' ? T : Math.max(T, (T + B - H) / 2)) + f.size;
      shown.forEach((_e, i) => { put(i, x, y); y += high; });
      if (left) L += W + 4; else R -= W + 4;
    }
  }

  // ---- What is round.
  const labels = (s: Series, g: X) => { const own = kid(s.x, 'c:dLbls'), d = own ?? kid(g, 'c:dLbls'); return d && !on(d, 'c:delete') && (['c:showVal', 'c:showPercent', 'c:showCatName', 'c:showSerName'] as const).some((k) => on(d, k)) ? { d, f: fontIn(d), format: kid(d, 'c:numFmt')?.a.formatCode ? unesc(kid(d, 'c:numFmt')!.a.formatCode) : undefined } : undefined; };
  const wording = (l: NonNullable<ReturnType<typeof labels>>, s: Series, i: number, sum?: number) => [on(l.d, 'c:showSerName') ? s.name : '', on(l.d, 'c:showCatName') ? s.cats[i] ?? '' : '', on(l.d, 'c:showVal') ? formatted(s.vals[i]!, l.format ?? s.format) : '', on(l.d, 'c:showPercent') && sum ? formatted(s.vals[i]! / sum, l.format && /%/.test(l.format) ? l.format : '0%') : ''].filter(Boolean).join('; ');
  if (round) {
    const { g, series, kind: k } = all[0], m = manual(plot), X0 = m?.x !== undefined && m.w ? m.x * w : L, Y0 = m?.y !== undefined && m.h ? m.y * h : T, W = m?.w ? m.w * w : R - L, H = m?.h ? m.h * h : B - T, r = Math.max(4, Math.min(W, H) / 2 - (labels(series[0], g) ? 8 : 2)), cx = X0 + W / 2, cy = Y0 + H / 2, hole = k === 'doughnut' ? Math.max(0.1, Math.min(0.9, +(val(g, 'c:holeSize') ?? 50) / 100)) : 0, from = (+(val(g, 'c:firstSliceAng') ?? 0) * Math.PI) / 180;
    series.slice(0, k === 'pie' ? 1 : undefined).forEach((s, j, list) => {
      const out = r * (hole ? hole + ((1 - hole) * (j + 1)) / list.length : 1), inn = r * (hole ? hole + ((1 - hole) * j) / list.length : 0), sum = s.vals.reduce<number>((a, v) => a + Math.abs(v ?? 0), 0) || 1, l = labels(s, g);
      let a = from;
      s.vals.forEach((v, i) => {
        const b = a + (Math.abs(v ?? 0) / sum) * 2 * Math.PI, at = (q: number, t: number) => `${n(cx + q * Math.sin(t))} ${n(cy - q * Math.cos(t))}`, big = b - a > Math.PI ? 1 : 0, mid = (a + b) / 2;
        if (v) {
          items.push(b - a > 2 * Math.PI - 1e-6 && !inn ? { ...rect(cx - out, cy - out, 2 * out, 2 * out, looks(s, i)), shape: 'ellipse' } : path(inn ? `M${at(out, a)}A${n(out)} ${n(out)} 0 ${big} 1 ${at(out, Math.min(b, a + 2 * Math.PI - 1e-4))}L${at(inn, Math.min(b, a + 2 * Math.PI - 1e-4))}A${n(inn)} ${n(inn)} 0 ${big} 0 ${at(inn, a)}Z` : `M${n(cx)} ${n(cy)}L${at(out, a)}A${n(out)} ${n(out)} 0 ${big} 1 ${at(out, b)}Z`, looks(s, i)));
          if (l) { const far = /^(outEnd|bestFit)$/.test(val(l.d, 'c:dLblPos') ?? '') && !inn, q = far ? out + l.f.size * 0.7 : inn ? (inn + out) / 2 : out * 0.65; items.push(label(wording(l, s, i, sum), cx + q * Math.sin(mid), cy - q * Math.cos(mid) + l.f.size * 0.35, l.f, far ? (Math.abs(Math.sin(mid)) < 0.2 ? 'middle' : Math.sin(mid) > 0 ? 'start' : 'end') : 'middle')); }
        }
        a = b;
      });
    });
    return items;
  }

  // ---- The axes: what they go from and to.
  const count = Math.max(1, ...every.map((s) => Math.max(s.vals.length, s.cats.length))), cats = every.find((s) => s.cats.length)?.cats ?? Array.from({ length: count }, (_, i) => String(i + 1));
  const stacks = (g: X) => /tacked$/.test(val(g, 'c:grouping') ?? ''), whole = (g: X) => val(g, 'c:grouping') === 'percentStacked';
  /** Where each value of a group starts and ends: on top of the ones before it, when they stand on each other. */
  const spans = new Map<Series, [number, number][]>();
  for (const { g, series } of all) {
    const up = Array(count).fill(0) as number[], down = Array(count).fill(0) as number[], sum = Array.from({ length: count }, (_, i) => series.reduce((a, s) => a + Math.abs(s.vals[i] ?? 0), 0) || 1);
    for (const s of series) spans.set(s, Array.from({ length: count }, (_, i) => { const v = (s.vals[i] ?? 0) / (whole(g) ? sum[i] : 1); if (!stacks(g)) return [0, v]; const side = v < 0 ? down : up, a = side[i]; side[i] += v; return [a, side[i]]; }));
  }
  const nice = (raw: number) => { const p = 10 ** Math.floor(Math.log10(raw)), k = raw / p; return (k <= 1 ? 1 : k <= 2 ? 2 : k <= 5 ? 5 : 10) * p; };
  const readAxis = (x: X): Axis => {
    const id = val(x, 'c:axId')!, scale = kid(x, 'c:scaling'), mine = all.filter((q) => q.g.kids.some((k) => k.name === 'c:axId' && k.a.val === id)), font = fontIn(x), horizontal = /^[tb]$/.test(val(x, 'c:axPos') ?? 'l'), flat = mine.some((q) => /^(scatter|bubble)$/.test(q.kind)) && horizontal;
    let vals = mine.flatMap((q) => q.series.flatMap((s) => (flat ? s.xs! : q.kind === 'scatter' || q.kind === 'bubble' || !stacks(q.g) ? s.vals : spans.get(s)!.map((p) => p[1])))).filter((v): v is number => v !== undefined);
    if (x.name !== 'c:valAx') vals = [];
    let lo = Math.min(...vals), hi = Math.max(...vals);
    if (!vals.length) [lo, hi] = [0, 1];
    if (mine.some((q) => whole(q.g))) [lo, hi] = [Math.min(0, lo), Math.max(hi, 0) || 1];
    else if (lo === hi) { if (lo > 0) lo = 0; else if (hi < 0) hi = 0; else hi = 1; }
    const own = (k: string) => { const v = val(scale, k); return v === undefined ? undefined : +v; }, omin = own('c:min'), omax = own('c:max'), bars = mine.some((q) => /^(bar|area)$/.test(q.kind)), room = Math.max(40, horizontal ? R - L - 40 : B - T - 30), log = own('c:logBase');
    const near = !bars && lo > 0 && (hi - lo) / hi < 0.1667, floor = omin ?? (lo >= 0 ? (near ? lo - (hi - lo) / 2 : 0) : lo - (hi - lo) * 0.05), top = omax ?? (mine.some((q) => whole(q.g)) ? hi : hi <= 0 ? 0 : hi + (hi - Math.min(floor, hi)) * 0.05);
    const most = Math.max(2, Math.floor(room / (horizontal ? font.size * 4.5 : font.size * 2.2))), step = Math.max(+(val(x, 'c:majorUnit') ?? 0) || nice((top - floor) / most || 1), (top - floor) / 200);
    const min = omin ?? Math.floor(floor / step + 1e-9) * step, max = omax ?? Math.max(min + step, Math.ceil(top / step - 1e-9) * step);
    return { x, id, cross: val(x, 'c:crossAx') ?? '', min: log ? Math.log10(omin ?? 10 ** Math.floor(Math.log10(Math.max(1e-12, lo)))) : min, max: log ? Math.log10(omax ?? 10 ** Math.ceil(Math.log10(Math.max(1e-12, hi)))) : max, step: log ? 1 : step, gone: on(x, 'c:delete'), back: val(scale, 'c:orientation') === 'maxMin', font, format: (() => { const f = kid(x, 'c:numFmt'), src = mine.flatMap((q) => q.series).find((s) => s.format)?.format; return mine.some((q) => whole(q.g)) ? '0%' : f && !/^(1|true)$/.test(f.a.sourceLinked ?? '') ? unesc(f.a.formatCode ?? 'General') : src ?? unesc(f?.a.formatCode ?? 'General'); })(), ...(log ? { log } : {}) };
  };
  const axes = plot.kids.filter((k) => /^c:(cat|val|date|ser)Ax$/.test(k.name)).map(readAxis), axisOf = (g: X, value: boolean) => { const ids = g.kids.filter((k) => k.name === 'c:axId').map((k) => k.a.val), mine = axes.filter((a) => ids.includes(a.id)), scatter = /^(scatter|bubble)$/.test(kind(g)); return scatter ? mine.find((a) => /^[tb]$/.test(val(a.x, 'c:axPos') ?? 'l') !== value) ?? mine[value ? 1 : 0] : mine.find((a) => (a.x.name === 'c:valAx') === value) ?? mine[value ? 1 : 0]; };

  // ---- Radar: the categories round, the values out from the middle.
  if (all[0].kind === 'radar') {
    const { g, series } = all[0], V = axisOf(g, true), C = axisOf(g, false), m = manual(plot), X0 = m?.w ? m.x! * w : L, Y0 = m?.h ? m.y! * h : T, W = m?.w ? m.w * w : R - L, H = m?.h ? m.h * h : B - T, f = C?.font ?? base, r = Math.max(5, Math.min(W / 2 - f.size * 2, H / 2 - f.size * 1.6)), cx = X0 + W / 2, cy = Y0 + H / 2, at = (i: number, v: number) => { const a = (2 * Math.PI * i) / count, q = r * Math.max(0, (v - V.min) / (V.max - V.min)); return [cx + q * Math.sin(a), cy - q * Math.cos(a)]; }, ring = (v: (i: number) => number) => `${Array.from({ length: count }, (_, i) => at(i, v(i)).map(n).join(' ')).map((p, i) => (i ? 'L' : 'M') + p).join('')}Z`;
    const grid = penOf(kid(kid(V.x, 'c:majorGridlines'), 'c:spPr'), { color: '#d9d9d9', opacity: 1, width: 0.75 });
    for (let v = V.min; v <= V.max + V.step / 1e6; v += V.step) { if (grid && kid(V.x, 'c:majorGridlines') && v > V.min) items.push(path(ring(() => v), { pen: grid })); if (!V.gone) items.push(label(formatted(+v.toPrecision(12), V.format), cx - 4, at(0, v)[1] + V.font.size * 0.35, V.font, 'end')); }
    for (const s of series) { const filled = val(g, 'c:radarStyle') === 'filled', d = ring((i) => s.vals[i] ?? V.min), pen = lineLook(s, 'radar'), mk = markerOf(s, g, 'radar'); items.push(path(d, filled ? looks(s) : pen ? { pen } : {}, !filled)); if (mk) s.vals.forEach((v, i) => { if (v !== undefined) { const [x, y] = at(i, v); items.push(sign(mk, x, y)); } }); }
    if (!C?.gone) cats.slice(0, count).forEach((t, i) => { const a = (2 * Math.PI * i) / count; items.push(label(t, cx + (r + f.size * 0.6) * Math.sin(a), cy - (r + f.size * 0.6) * Math.cos(a) + f.size * 0.35, f, Math.abs(Math.sin(a)) < 0.05 ? 'middle' : Math.sin(a) > 0 !== isRtl(t) ? 'start' : 'end')); });
    return items;
  }

  // ---- The plot between its axes.
  const main = all[0], turned = main.kind === 'bar' && val(main.g, 'c:barDir') === 'bar', V = axisOf(main.g, true), C = axisOf(main.g, false);
  if (!V || !C) return null;
  const scatter = /^(scatter|bubble)$/.test(main.kind), second = axes.find((a) => a.x.name === 'c:valAx' && a !== V && a !== C && !a.gone), ticks = (a: Axis) => { const out: number[] = []; for (let v = a.min; v <= a.max + a.step / 1e6 && out.length < 300; v += a.step) out.push(+v.toPrecision(12)); return out; }, sayTick = (a: Axis, v: number) => formatted(a.log ? 10 ** v : v, a.format);
  const longest = (a: Axis) => Math.max(0, ...ticks(a).map((v) => textWidth(sayTick(a, v), a.font.size, a.font.bold)));
  const across = turned ? V : C, up = turned ? C : V, catText = (i: number) => cats[i] ?? '', axisTitle = (a: Axis) => { const t = kid(a.x, 'c:title'), text = t && words(kid(t, 'c:tx')); if (!t || !text) return undefined; return title(t, text, fontOf(kid(deep(kid(t, 'c:tx'), 'a:r'), 'a:rPr'), fontOf(deep(kid(t, 'c:tx'), 'a:defRPr'), fontIn(t), theme), theme), 200); };
  const inner = manual(plot), leftTitle = axisTitle(up), downTitle = axisTitle(across), upLabels = up.gone || val(up.x, 'c:tickLblPos') === 'none' ? 0 : turned ? Math.min((R - L) * 0.4, Math.max(...Array.from({ length: count }, (_, i) => textWidth(catText(i), C.font.size, C.font.bold)))) : longest(up);
  const onRight = up.back ? false : val(up.x, 'c:axPos') === 'r' || (across.back && !/^(max)$/.test(val(up.x, 'c:crosses') ?? ''));
  let x0 = L + (onRight ? 0 : upLabels + (upLabels ? 6 : 0) + (leftTitle?.high ?? 0)), x1 = R - (onRight ? upLabels + 6 + (leftTitle?.high ?? 0) : 0) - (second ? longest(second) + 6 : 0) - 2, y0 = T + up.font.size * 0.4, y1 = B - (downTitle ? downTitle.high + 2 : 0);
  const slot = (x1 - x0) / count, catLines = (width: number) => Array.from({ length: count }, (_, i) => wrap(catText(i), C.font.size, C.font.bold, width)), skip = !turned && !scatter ? Math.max(1, +(val(C.x, 'c:tickLblSkip') ?? 0) || Math.ceil((count * C.font.size * 1.15) / (x1 - x0))) : 1;
  const flatLabels = catLines(Math.max(slot * skip - 2, C.font.size)), tilt = !turned && !scatter && !C.gone && flatLabels.some((l, i) => i % skip === 0 && l.some((t) => textWidth(t, C.font.size, C.font.bold) > slot * skip + 2)), tall = turned || scatter ? across.font.size * 1.2 : tilt ? Math.min((y1 - y0) * 0.45, Math.max(...Array.from({ length: count }, (_, i) => (i % skip ? 0 : textWidth(catText(i), C.font.size, C.font.bold)))) * 0.72 + C.font.size) : Math.max(1, ...flatLabels.filter((_l, i) => i % skip === 0).map((l) => l.length)) * C.font.size * 1.2;
  if (!across.gone && val(across.x, 'c:tickLblPos') !== 'none') y1 -= tall + 5;
  if (inner?.w && inner.h && inner.inner) { x0 = inner.x! * w; y0 = inner.y! * h; x1 = x0 + inner.w * w; y1 = y0 + inner.h * h; }
  if (x1 - x0 < 5 || y1 - y0 < 5) return null;
  const ground2 = fillOf(kid(plot, 'c:spPr'), undefined), frame = penOf(kid(plot, 'c:spPr'), undefined);
  if (ground2 || frame) items.push(rect(x0, y0, x1 - x0, y1 - y0, { ...(ground2 ? { fill: ground2 } : {}), ...(frame ? { pen: frame } : {}) }));
  const place = (a: Axis, v: number, from: number, to: number) => { const t = ((a.log ? Math.log10(Math.max(1e-300, v)) : v) - a.min) / (a.max - a.min); return from + (a.back ? 1 - t : t) * (to - from); };
  const VX = (v: number, a = V) => (turned ? place(a, v, x0, x1) : place(a, v, y1, y0)), clampV = (v: number, a = V) => Math.max(a.min, Math.min(a.max, v)), between = val(V.x, 'c:crossBetween') !== 'midCat' || main.kind === 'bar', CX = (i: number) => { const t = between ? (i + 0.5) / count : count > 1 ? i / (count - 1) : 0.5, q = C.back ? 1 - t : t; return turned ? y1 - q * (y1 - y0) : x0 + q * (x1 - x0); }, PX = (v: number) => place(C, v, x0, x1);
  const grids = (a: Axis, vertical: boolean) => { const g = kid(a.x, 'c:majorGridlines'); if (!g) return; const pen = penOf(kid(g, 'c:spPr'), { color: '#d9d9d9', opacity: 1, width: 0.75 }); if (!pen) return; const at = a.x.name === 'c:valAx' ? ticks(a).map((v) => (vertical ? place(a, a.log ? 10 ** v : v, x0, x1) : place(a, a.log ? 10 ** v : v, y1, y0))) : Array.from({ length: count + 1 }, (_, i) => (vertical ? x0 + (i / count) * (x1 - x0) : y0 + (i / count) * (y1 - y0))); for (const p of at) items.push(vertical ? lineAt(p, y0, p, y1, pen) : lineAt(x0, p, x1, p, pen)); };
  grids(V, turned); grids(C, !turned);

  // ---- What is in it.
  for (const { g, kind: k, series } of all) {
    const v2 = axisOf(g, true) ?? V, Y = (v: number) => (turned ? place(v2, clampV(v, v2), x0, x1) : place(v2, v2.log ? v : clampV(v, v2), y1, y0)), zero = v2.log ? 10 ** v2.min : clampV(0, v2);
    if (k === 'bar') {
      const gap = +(val(g, 'c:gapWidth') ?? 150) / 100, over = stacks(g) ? 1 : +(val(g, 'c:overlap') ?? 0) / 100, N = stacks(g) ? 1 : series.length, unit = (turned ? y1 - y0 : x1 - x0) / count, thick = unit / (N - (N - 1) * over + gap);
      series.forEach((s, j) => spans.get(s)!.forEach(([a, b], i) => {
        if (s.vals[i] === undefined) return;
        const place2 = (stacks(g) ? 0 : (C.back !== turned && turned ? N - 1 - j : C.back && !turned ? N - 1 - j : turned ? N - 1 - j : j)) * thick * (1 - over), from = CX(i) - unit / 2 + (gap * thick) / 2 + place2, p = Y(stacks(g) ? a : zero), q = Y(b), lo = Math.min(p, q), len = Math.abs(p - q);
        items.push(turned ? rect(lo, from, len, thick, looks(s, i)) : rect(from, lo, thick, len, looks(s, i)));
        const l = labels(s, g);
        if (l) { const t = wording(l, s, i), out = !stacks(g) && !/^(ctr|inEnd|inBase)$/.test(val(l.d, 'c:dLblPos') ?? ''), up2 = b >= 0; items.push(turned ? label(t, out ? q + (up2 ? 3 : -3) : (p + q) / 2, from + thick / 2 + l.f.size * 0.35, l.f, out ? (up2 ? 'start' : 'end') : 'middle') : label(t, from + thick / 2, out ? (up2 ? q - 3 : q + l.f.size) : (p + q) / 2 + l.f.size * 0.35, l.f, 'middle')); }
      }));
    } else if (k === 'area') {
      for (const s of [...series].reverse()) { const p = spans.get(s)!, live = p.map((_q, i) => i).filter((i) => i < Math.max(s.vals.length, 1)); if (live.length) items.push(path(`${live.map((i, j) => `${j ? 'L' : 'M'}${n(CX(i))} ${n(Y(p[i][1]))}`).join('')}${[...live].reverse().map((i) => `L${n(CX(i))} ${n(Y(stacks(g) ? p[i][0] : zero))}`).join('')}Z`, looks(s))); }
    } else {
      const point = (s: Series, i: number): [number, number] | undefined => { const v = k === 'scatter' || k === 'bubble' ? s.vals[i] : stacks(g) && s.vals[i] !== undefined ? spans.get(s)![i][1] : s.vals[i]; if (v === undefined) return undefined; if (s.xs) { const x = s.xs[i]; return x === undefined ? undefined : [PX(x), Y(v)]; } return [CX(i), Y(v)]; };
      if (k === 'stock' || kid(g, 'c:hiLowLines')) for (let i = 0; i < count; i++) { const v = series.map((s) => s.vals[i]).filter((q): q is number => q !== undefined), pen = penOf(kid(kid(g, 'c:hiLowLines'), 'c:spPr'), { color: '#404040', opacity: 1, width: 0.75 }); if (v.length > 1 && pen && kid(g, 'c:hiLowLines')) items.push(lineAt(CX(i), Y(Math.max(...v)), CX(i), Y(Math.min(...v)), pen)); }
      const bars = kid(g, 'c:upDownBars');
      if (bars && series.length > 1) for (let i = 0; i < count; i++) { const a = series[0].vals[i], b = series[series.length - 1].vals[i]; if (a === undefined || b === undefined) continue; const pr = kid(kid(bars, b >= a ? 'c:upBars' : 'c:downBars'), 'c:spPr'), W = (x1 - x0) / count / (1 + +(val(bars, 'c:gapWidth') ?? 150) / 100), fill = fillOf(pr, b >= a ? '#ffffff' : '#404040'), pen = penOf(pr, { color: '#404040', opacity: 1, width: 0.75 }); items.push(rect(CX(i) - W / 2, Math.min(Y(a), Y(b)), W, Math.abs(Y(a) - Y(b)), { ...(fill ? { fill } : {}), ...(pen ? { pen } : {}) })); }
      const most = Math.max(1, ...series.flatMap((s) => (s.sizes ?? []).map((v) => Math.abs(v ?? 0))));
      for (const s of series) {
        const at = Array.from({ length: s.vals.length }, (_, i) => point(s, i));
        if (k === 'bubble') { at.forEach((p, i) => { if (!p) return; const r = Math.sqrt(Math.abs(s.sizes?.[i] ?? most) / most) * Math.min(x1 - x0, y1 - y0) * 0.125 * (+(val(g, 'c:bubbleScale') ?? 100) / 100); items.push({ ...rect(p[0] - r, p[1] - r, 2 * r, 2 * r, looks(s, i)), shape: 'ellipse' }); }); continue; }
        const pen = lineLook(s, k), m = markerOf(s, g, k), smooth = on(s.x, 'c:smooth');
        if (pen) {
          let d = '', run: [number, number][] = [];
          const flush = () => { if (run.length > 1) d += run.map((p, i) => { if (!i) return `M${n(p[0])} ${n(p[1])}`; if (!smooth) return `L${n(p[0])} ${n(p[1])}`; const a = run[i - 1], z = run[Math.max(0, i - 2)], b = run[Math.min(run.length - 1, i + 1)]; return `C${n(a[0] + (p[0] - z[0]) / 6)} ${n(a[1] + (p[1] - z[1]) / 6)} ${n(p[0] - (b[0] - a[0]) / 6)} ${n(p[1] - (b[1] - a[1]) / 6)} ${n(p[0])} ${n(p[1])}`; }).join(''); run = []; };
          for (const p of at) if (p) run.push(p); else if (val(chart, 'c:dispBlanksAs') !== 'span') flush();
          flush();
          if (d) items.push(path(d, { pen }, true));
        }
        const l = labels(s, g);
        at.forEach((p, i) => { if (!p) return; if (m) items.push(sign(m, p[0], p[1])); if (l) { const pos = val(l.d, 'c:dLblPos') ?? 'r'; items.push(label(wording(l, s, i), p[0] + (pos === 'r' ? 5 : pos === 'l' ? -5 : 0), p[1] + (pos === 't' ? -6 : pos === 'b' ? l.f.size + 4 : l.f.size * 0.35), l.f, pos === 'r' ? 'start' : pos === 'l' ? 'end' : 'middle')); } });
      }
    }
    if (g.kids.some((k2) => k2.name === 'c:ser' && (kid(k2, 'c:trendline') || kid(k2, 'c:errBars')))) lose(say('import.chart-trend'));
  }

  // ---- The axes on top.
  const line = (a: Axis) => penOf(kid(a.x, 'c:spPr'), kid(a.x, 'c:spPr') ? undefined : { color: '#808080', opacity: 1, width: 0.75 }), low = (a: Axis) => val(a.x, 'c:tickLblPos') === 'low';
  const base0 = turned ? (C.gone ? x0 : Math.max(x0, Math.min(x1, VX(clampV(0))))) : V.log ? y1 : Math.max(y0, Math.min(y1, VX(clampV(0))));
  const downAt = turned ? (V.gone ? y1 : C.back ? y0 : y1) : base0, upAt = turned ? base0 : onRight ? x1 : x0;
  if (!across.gone) {
    const pen = line(across), f = across.font, y = turned || low(across) ? y1 : downAt, none = val(across.x, 'c:tickLblPos') === 'none';
    if (pen) items.push(lineAt(x0, downAt, x1, downAt, pen));
    if (!none) {
      if (turned || scatter) for (const v of ticks(across)) items.push(label(sayTick(across, v), place(across, across.log ? 10 ** v : v, x0, x1), y + 3 + f.size, f, 'middle'));
      else for (let i = 0; i < count; i += skip) { if (tilt) { const t = catText(i); if (t) items.push(label(t, CX(i) + f.size * 0.3, y + 4 + f.size * 0.6, f, isRtl(t) ? 'start' : 'end', -45)); } else flatLabels[i].forEach((t, j) => items.push(label(t, CX(i), y + 3 + f.size * (1 + 1.2 * j), f, 'middle'))); }
    }
    if (downTitle) { let ty = Math.min(h - 2, B); if (legend && /^b$/.test(val(legend, 'c:legendPos') ?? '')) ty = B; ty -= downTitle.high - downTitle.f.size; for (const l of downTitle.lines) { items.push(label(l, (x0 + x1) / 2, ty, downTitle.f, 'middle')); ty += downTitle.f.size * 1.2; } }
  }
  const beside = (a: Axis, x: number, right: boolean, catsHere: boolean) => {
    const pen = line(a), f = a.font;
    if (pen) items.push(lineAt(catsHere ? base0 : x, y0, catsHere ? base0 : x, y1, pen));
    if (val(a.x, 'c:tickLblPos') === 'none') return;
    const put = (t: string, y: number) => { if (t) items.push(label(t, right ? x + 5 : x - 5, y + f.size * 0.35, f, right !== isRtl(t) ? 'start' : 'end')); };
    if (catsHere) for (let i = 0; i < count; i++) put(catText(i), CX(i)); else for (const v of ticks(a)) put(sayTick(a, v), place(a, a.log ? 10 ** v : v, y1, y0));
  };
  if (!up.gone) {
    beside(up, turned && !low(up) ? x0 : upAt, onRight, turned);
    if (leftTitle) { let x = onRight ? w - 6 : L + leftTitle.f.size * 0.85; for (const l of leftTitle.lines) { items.push(label(l, x, (y0 + y1) / 2, leftTitle.f, 'middle', -90)); x += leftTitle.f.size * 1.2; } }
  }
  if (second && !turned) beside(second, x1, true, false);
  return items;
}

/** SmartArt, by the shapes Word drew of it (`dsp:`), its tags named as any drawing's are: readDrawing reads the shapes, and the words come here. */
export function smartLabels(root: X, xml: string, theme: Paints): Item[] {
  const out: Item[] = [], EMU = 12700;
  const walk = (x: X) => {
    for (const s of x.kids) {
      if (s.name === 'wps:wsp') {
        const body = kid(s, 'dsp:txBody'), f = kid(s, 'dsp:txXfrm') ?? kid(kid(s, 'wps:spPr'), 'a:xfrm'), o = kid(f, 'a:off'), e = kid(f, 'a:ext'), pr = kid(body, 'a:bodyPr');
        if (!body || !o || !e) continue;
        const ins = (k: string) => +(pr?.a[k] ?? (/^[lr]/.test(k) ? 91440 : 45720)) / EMU, X0 = +o.a.x / EMU + ins('lIns'), Y0 = +o.a.y / EMU + ins('tIns'), W = +e.a.cx / EMU - ins('lIns') - ins('rIns'), H = +e.a.cy / EMU - ins('tIns') - ins('bIns');
        const color = colorIn(kid(kid(s, 'wps:style'), 'a:fontRef'), theme)?.color ?? '#000000', lines: { t: string; f: Font; how: string; x: number; high: number; before: number }[] = [];
        body.kids.filter((k) => k.name === 'a:p').forEach((p, pi) => {
          const pPr = kid(p, 'a:pPr'), runs = p.kids.filter((k) => k.name === 'a:r'), t = runs.map((r) => { const q = kid(r, 'a:t'); return q ? unesc(xml.slice(q.in, q.out)) : ''; }).join(''), font = fontOf(kid(runs[0], 'a:rPr') ?? kid(p, 'a:endParaRPr'), { size: 18, color, bold: false, italic: false, family: bodyFont(theme) }, theme), left = +(pPr?.a.marL ?? 0) / EMU, sign = kid(pPr, 'a:buChar')?.a.char, k = +(kid(kid(pPr, 'a:lnSpc'), 'a:spcPct')?.a.val ?? 100000) / 100000;
          const how = pPr?.a.algn ?? 'l', rtl = pPr?.a.rtl === '1';
          (t.trim() ? wrap(t, font.size, font.bold, Math.max(10, W - left)) : ['']).forEach((l, i) => lines.push({ t: !i && sign && l ? `${/[\ue000-\uf8ff]/.test(sign) ? '•' : sign} ${l}` : l, f: font, how: rtl && how === 'l' ? 'r' : how, x: rtl ? 0 : left - (!i && sign ? textWidth('• ', font.size) : 0), high: font.size * 1.2 * k, before: pi && !i ? font.size * 0.2 : 0 }));
        });
        if (!lines.some((l) => l.t)) continue;
        const high = lines.reduce((a, l) => a + l.high + l.before, 0);
        let y = Y0 + (pr?.a.anchor === 'ctr' ? (H - high) / 2 : pr?.a.anchor === 'b' ? H - high : 0);
        for (const l of lines) { y += l.before; if (l.t) { const rtl = isRtl(l.t), at = l.how === 'ctr' ? [X0 + W / 2, 'middle'] : l.how === 'r' ? [X0 + W, rtl ? 'start' : 'end'] : [X0 + l.x, rtl ? 'end' : 'start']; out.push(label(l.t, at[0] as number, y + l.high * 0.78, l.f, at[1] as Label['anchor'], 0)); } y += l.high; }
      } else walk(s);
    }
  };
  walk(root);
  return out;
}
