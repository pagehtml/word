// A drawing: an image of type image/svg+xml. A browser draws it whole;
// the PDF, the Word file and the editor need what is in it. This reads the part of SVG the format
// has: paths and the basic shapes, filled and stroked with plain colors, and PNG or JPEG pictures.
// Everything comes out as lines and curves in the units of the viewBox, transforms applied.
import { parseFragment } from 'parse5';
import { dataUrlBytes } from './image';

export type Step = ['M' | 'L', number, number] | ['C', number, number, number, number, number, number] | ['Z'];
export interface SvgShape {
  kind: 'path' | 'rect' | 'ellipse' | 'line'; steps: Step[];
  /** Colors as written; null: none. */
  fill: string | null; stroke: string | null; fillOpacity: number; strokeOpacity: number;
  width: number; dash?: number[]; cap: 'butt' | 'round' | 'square'; join: 'miter' | 'round' | 'bevel'; evenOdd?: true;
  /** `rx` of a rect, in the units of the viewBox. */
  round?: number;
}
/** A picture in it: its unit square goes where `m` puts it (y down). */
export interface SvgPicture { kind: 'image'; href: string; m: Matrix }
/** A line of text in it, its baseline from 0 0 of `m`. The layout draws it with the fonts of the document. */
export interface SvgText { kind: 'text'; text: string; m: Matrix; size: number; family: string; bold: boolean; italic: boolean; anchor: 'start' | 'middle' | 'end'; rtl: boolean; fill: string; opacity: number; /** On a path (`textPath`) and not on a straight line: in the units of `m`, and how far along it, 0 to 1, the text is anchored. */ on?: { d: string; at: number; art?: ArtKind } }
/** What the editor bends words to; it stays in the file, to be changed (`data-pagehtml-art`). */
export type ArtKind = 'arch' | 'valley' | 'wave' | 'circle';
export interface Svg {
  width: number; height: number;
  view: [number, number, number, number];
  /** `preserveAspectRatio="none"`: it fills its box; otherwise it stands in the middle in its own shape. */
  stretch: boolean;
  items: (SvgShape | SvgPicture | SvgText)[];
  /** What the format does not have, by name. */
  lost: string[];
}
export type Matrix = [number, number, number, number, number, number];
interface Node { tagName?: string; value?: string; attrs?: { name: string; value: string }[]; childNodes?: Node[] }

const mul = (a: Matrix, b: Matrix): Matrix => [a[0] * b[0] + a[2] * b[1], a[1] * b[0] + a[3] * b[1], a[0] * b[2] + a[2] * b[3], a[1] * b[2] + a[3] * b[3], a[0] * b[4] + a[2] * b[5] + a[4], a[1] * b[4] + a[3] * b[5] + a[5]];
const numbers = (v: string) => (v.match(/[-+]?(?:\d+\.?\d*|\.\d+)(?:e[-+]?\d+)?/gi) ?? []).map(Number);

function transform(v: string | undefined): Matrix {
  let m: Matrix = [1, 0, 0, 1, 0, 0];
  for (const [, name, args] of (v ?? '').matchAll(/(\w+)\s*\(([^)]*)\)/g)) {
    const [a = 0, b, c, d = 0, e = 0, f = 0] = numbers(args), r = (a * Math.PI) / 180;
    if (name === 'translate') m = mul(m, [1, 0, 0, 1, a, b ?? 0]);
    else if (name === 'scale') m = mul(m, [a, 0, 0, b ?? a, 0, 0]);
    else if (name === 'rotate') m = mul(mul(mul(m, [1, 0, 0, 1, b ?? 0, c ?? 0]), [Math.cos(r), Math.sin(r), -Math.sin(r), Math.cos(r), 0, 0]), [1, 0, 0, 1, -(b ?? 0), -(c ?? 0)]);
    else if (name === 'matrix') m = mul(m, [a, b ?? 0, c ?? 0, d, e, f]);
  }
  return m;
}

/** An elliptical arc as cubic curves (SVG 1.1, F.6). */
function arc(x1: number, y1: number, rx: number, ry: number, turn: number, large: boolean, sweep: boolean, x2: number, y2: number): Step[] {
  rx = Math.abs(rx); ry = Math.abs(ry);
  if (!rx || !ry) return [['L', x2, y2]];
  if (x1 === x2 && y1 === y2) return [];
  const p = (turn * Math.PI) / 180, cos = Math.cos(p), sin = Math.sin(p), dx = (x1 - x2) / 2, dy = (y1 - y2) / 2, x = cos * dx + sin * dy, y = -sin * dx + cos * dy;
  const grow = (x * x) / (rx * rx) + (y * y) / (ry * ry);
  if (grow > 1) { rx *= Math.sqrt(grow); ry *= Math.sqrt(grow); }
  const k = Math.sqrt(Math.max(0, (rx * rx * ry * ry - rx * rx * y * y - ry * ry * x * x) / (rx * rx * y * y + ry * ry * x * x))) * (large === sweep ? -1 : 1);
  const cx = (k * rx * y) / ry, cy = (-k * ry * x) / rx, ox = cos * cx - sin * cy + (x1 + x2) / 2, oy = sin * cx + cos * cy + (y1 + y2) / 2;
  const from = Math.atan2((y - cy) / ry, (x - cx) / rx);
  let by = Math.atan2((-y - cy) / ry, (-x - cx) / rx) - from;
  if (sweep && by < 0) by += 2 * Math.PI; if (!sweep && by > 0) by -= 2 * Math.PI;
  const n = Math.max(1, Math.ceil(Math.abs(by) / (Math.PI / 2) - 1e-9)), d = by / n, t = (4 / 3) * Math.tan(d / 4), out: Step[] = [];
  const at = (u: number, v: number): [number, number] => [ox + cos * rx * u - sin * ry * v, oy + sin * rx * u + cos * ry * v];
  for (let i = 0; i < n; i++) {
    const a = from + i * d, b = a + d, ca = Math.cos(a), sa = Math.sin(a), cb = Math.cos(b), sb = Math.sin(b);
    out.push(['C', ...at(ca - t * sa, sa + t * ca), ...at(cb + t * sb, sb - t * cb), ...at(cb, sb)]);
  }
  return out;
}

/** The `d` of a path, as moves, lines and curves. */
export function pathSteps(d: string): Step[] {
  const out: Step[] = [];
  let x = 0, y = 0, sx = 0, sy = 0, cx = 0, cy = 0, was = '';
  for (const [, cmd, rest] of d.matchAll(/([a-zA-Z])([^a-zA-Z]*(?:e[-+]?\d+[^a-zA-Z]*)*)/g)) {
    const up = cmd.toUpperCase(), rel = cmd !== up;
    // The flags of an arc may stand with no space after them.
    const ns = up === 'A' ? [...rest.matchAll(/\s*,?\s*([-+]?[\d.]+(?:e[-+]?\d+)?)[\s,]+([-+]?[\d.]+(?:e[-+]?\d+)?)[\s,]+([-+]?[\d.]+(?:e[-+]?\d+)?)[\s,]+([01])[\s,]*([01])[\s,]*([-+]?(?:\d+\.?\d*|\.\d+)(?:e[-+]?\d+)?)[\s,]*([-+]?(?:\d+\.?\d*|\.\d+)(?:e[-+]?\d+)?)/g)].flatMap((m) => m.slice(1).map(Number)) : numbers(rest);
    const size = { M: 2, L: 2, H: 1, V: 1, C: 6, S: 4, Q: 4, T: 2, A: 7, Z: 0 }[up];
    if (size === undefined) break;
    if (!size) { out.push(['Z']); x = sx; y = sy; was = 'Z'; continue; }
    for (let i = 0; i + size <= ns.length; i += size) {
      const a = ns.slice(i, i + size), X = (k: number) => a[k] + (rel ? x : 0), Y = (k: number) => a[k] + (rel ? y : 0);
      let nx = x, ny = y;
      if (up === 'M' && i === 0) { nx = sx = X(0); ny = sy = Y(1); out.push(['M', nx, ny]); }
      else if (up === 'M' || up === 'L') { nx = X(0); ny = Y(1); out.push(['L', nx, ny]); }
      else if (up === 'H') { nx = X(0); out.push(['L', nx, y]); }
      else if (up === 'V') { ny = Y(0); out.push(['L', x, ny]); }
      else if (up === 'C') { nx = X(4); ny = Y(5); cx = X(2); cy = Y(3); out.push(['C', X(0), Y(1), cx, cy, nx, ny]); }
      else if (up === 'S') { const [px, py] = /[CS]/.test(was) ? [2 * x - cx, 2 * y - cy] : [x, y]; nx = X(2); ny = Y(3); cx = X(0); cy = Y(1); out.push(['C', px, py, cx, cy, nx, ny]); }
      else if (up === 'Q' || up === 'T') {
        if (up === 'Q') { cx = X(0); cy = Y(1); nx = X(2); ny = Y(3); } else { [cx, cy] = /[QT]/.test(was) ? [2 * x - cx, 2 * y - cy] : [x, y]; nx = X(0); ny = Y(1); }
        out.push(['C', x + (2 / 3) * (cx - x), y + (2 / 3) * (cy - y), nx + (2 / 3) * (cx - nx), ny + (2 / 3) * (cy - ny), nx, ny]);
      } else { nx = X(5); ny = Y(6); out.push(...arc(x, y, a[0], a[1], a[2], !!a[3], !!a[4], nx, ny)); }
      x = nx; y = ny; was = up;
    }
  }
  return out;
}

const read = new Map<string, Svg | null>();
/** The drawing in a `data:` URL, or null when it is not one. */
export function readSvg(src: string): Svg | null {
  let hit = read.get(src);
  if (hit === undefined) {
    if (read.size > 200) read.clear();
    let text = '';
    try { text = new TextDecoder().decode(dataUrlBytes(src)); } catch { /* not a URL of one */ }
    read.set(src, (hit = svgOf(text)));
  }
  return hit;
}

/** What each element of a drawing may have, besides its paint. */
const DRAWN: Record<string, string> = {
  svg: 'viewbox width height preserveaspectratio', g: '', defs: '', path: 'd', line: 'x1 y1 x2 y2', polyline: 'points', polygon: 'points', circle: 'cx cy r', ellipse: 'cx cy rx ry',
  rect: 'x y width height rx ry', image: 'x y width height href xlink:href preserveaspectratio', text: 'x y', textpath: 'href xlink:href startoffset data-pagehtml-art',
};
const PAINTED = /^(transform|opacity|color|fill|stroke|(fill|stroke)-opacity|fill-rule|stroke-(width|dasharray|linecap|linejoin)|font-(size|family|weight|style)|text-anchor|direction)$/;
/** What says nothing of how it looks. */
const SILENT = /^(id|class|role|version|baseprofile|xmlns(:.*)?|xml:.*|data-.*|aria-.*)$/;

export function svgOf(text: string): Svg | null {
  const root = ((parseFragment(text.replace(/<\?xml[^>]*>|<!DOCTYPE[^>]*>/gi, '')) as unknown as Node).childNodes ?? []).find((n) => n.tagName === 'svg');
  if (!root) return null;
  const attr = (n: Node, k: string) => n.attrs?.find((a) => a.name === k)?.value;
  const length = (v: string | undefined) => { const m = /^\s*([\d.]+)(px|pt|cm|mm|in)?\s*$/.exec(v ?? ''); return m ? +m[1] * ({ pt: 96 / 72, cm: 96 / 2.54, mm: 96 / 25.4, in: 96 } as Record<string, number>)[m[2]] || +m[1] : 0; };
  const box = numbers(attr(root, 'viewBox') ?? ''), w0 = length(attr(root, 'width')), h0 = length(attr(root, 'height'));
  const view = (box.length === 4 && box[2] > 0 && box[3] > 0 ? box : [0, 0, w0 || 300, h0 || 150]) as Svg['view'];
  const width = w0 || (h0 ? (h0 * view[2]) / view[3] : view[2]), height = h0 || (w0 ? (w0 * view[3]) / view[2] : view[3]);
  const out: Svg = { width, height, view, stretch: attr(root, 'preserveAspectRatio') === 'none', items: [], lost: [] };
  const lose = (what: string) => { if (!out.lost.includes(what)) out.lost.push(what); };
  type Paint = Record<string, string>;
  const PAINT = ['fill', 'stroke', 'fill-opacity', 'stroke-opacity', 'stroke-width', 'stroke-dasharray', 'stroke-linecap', 'stroke-linejoin', 'fill-rule', 'color', 'font-size', 'font-family', 'font-weight', 'font-style', 'text-anchor', 'direction'];
  const check = (n: Node) => {
    const tag = n.tagName?.toLowerCase(), own = tag === undefined ? undefined : DRAWN[tag];
    if (own === undefined) return;
    for (const a of n.attrs ?? []) { const k = a.name.toLowerCase(); if (!own.split(' ').includes(k) && !PAINTED.test(k) && (k === 'data-pagehtml-art' || !SILENT.test(k))) lose(`${a.name} on ${n.tagName}`); }
    for (const c of n.childNodes ?? []) check(c);
  };
  check(root);
  const named = new Map<string, string>();
  const name = (n: Node) => { for (const c of n.childNodes ?? []) { const id = attr(c, 'id'), d = attr(c, 'd'); if (id && d) named.set(id, d); name(c); } };
  name(root);
  const walk = (n: Node, m: Matrix, up: Paint, opacity: number) => {
    for (const c of n.childNodes ?? []) {
      const tag = c.tagName;
      if (!tag || /^(title|desc|metadata)$/.test(tag) || (tag === 'defs' && (c.childNodes ?? []).every((k) => !k.tagName || k.tagName === 'path'))) continue;
      const paint: Paint = { ...up }, own = Object.fromEntries((attr(c, 'style') ?? '').split(';').map((d) => d.split(':').map((x) => x.trim())).filter((d) => d.length === 2));
      for (const k of PAINT) { const v = own[k] ?? attr(c, k); if (v !== undefined && v !== 'inherit') paint[k] = v; }
      const seen = opacity * +(own.opacity ?? attr(c, 'opacity') ?? 1), M = mul(m, transform(attr(c, 'transform')));
      const v = (k: string) => +(attr(c, k) ?? 0) || 0;
      if (tag === 'g') { walk(c, M, paint, seen); continue; }
      if (tag === 'image') {
        const href = attr(c, 'href') ?? attr(c, 'xlink:href') ?? '';
        if (/^data:image\/(png|jpe?g)[;,]/.test(href)) out.items.push({ kind: 'image', href, m: mul(M, [v('width'), 0, 0, v('height'), v('x'), v('y')]) }); else lose('image');
        continue;
      }
      if (tag === 'text') {
        const along = (c.childNodes ?? []).find((k) => k.tagName?.toLowerCase() === 'textpath'), d = along && named.get((attr(along, 'href') ?? attr(along, 'xlink:href') ?? '').slice(1)), start = (along && attr(along, 'startoffset')) || attr(along ?? c, 'startOffset') || '0', art = along && /^(arch|valley|wave|circle)$/.exec(attr(along, 'data-pagehtml-art') ?? '')?.[0];
        const says = (x: Node): string => x.value ?? (x.childNodes ?? []).map((k) => { if (k.tagName && !(k === along && d)) lose(`${k.tagName} in a text`); return says(k); }).join(''), t = says(c).replace(/\s+/g, ' ').trim(), fill = paint.fill ?? 'black';
        if (t && fill !== 'none') out.items.push({
          kind: 'text', text: t, m: d ? M : mul(M, [1, 0, 0, 1, v('x'), v('y')]), ...(d ? { on: { d, at: /%$/.test(start) ? parseFloat(start) / 100 : parseFloat(start) / (pathWalk(pathSteps(d)).length || 1), ...(art ? { art: art as ArtKind } : {}) } } : {}), size: length(paint['font-size'] ?? '16'), family: paint['font-family'] ?? '', bold: /^(bold|[6-9]00)$/.test(paint['font-weight'] ?? ''), italic: /italic|oblique/.test(paint['font-style'] ?? ''),
          anchor: (/^(middle|end)$/.exec(paint['text-anchor'] ?? '')?.[0] ?? 'start') as SvgText['anchor'], rtl: paint.direction === 'rtl', fill: fill === 'currentColor' ? paint.color ?? 'black' : fill, opacity: seen * +(paint['fill-opacity'] ?? 1),
        });
        continue;
      }
      let steps: Step[], kind: SvgShape['kind'] = 'path', round = 0;
      if (tag === 'path') steps = pathSteps(attr(c, 'd') ?? '');
      else if (tag === 'rect') {
        const [x, y, w, h] = [v('x'), v('y'), v('width'), v('height')], r = Math.min(+(attr(c, 'rx') ?? attr(c, 'ry') ?? 0) || 0, w / 2, h / 2);
        kind = 'rect'; round = r;
        steps = r ? pathSteps(`M${x + r} ${y}H${x + w - r}A${r} ${r} 0 0 1 ${x + w} ${y + r}V${y + h - r}A${r} ${r} 0 0 1 ${x + w - r} ${y + h}H${x + r}A${r} ${r} 0 0 1 ${x} ${y + h - r}V${y + r}A${r} ${r} 0 0 1 ${x + r} ${y}Z`) : [['M', x, y], ['L', x + w, y], ['L', x + w, y + h], ['L', x, y + h], ['Z']];
      } else if (tag === 'circle' || tag === 'ellipse') {
        const rx = tag === 'circle' ? v('r') : v('rx'), ry = tag === 'circle' ? rx : v('ry'), x = v('cx'), y = v('cy');
        kind = 'ellipse';
        steps = rx && ry ? pathSteps(`M${x - rx} ${y}A${rx} ${ry} 0 0 1 ${x + rx} ${y}A${rx} ${ry} 0 0 1 ${x - rx} ${y}Z`) : [];
      } else if (tag === 'line') { kind = 'line'; steps = [['M', v('x1'), v('y1')], ['L', v('x2'), v('y2')]]; paint.fill = 'none'; }
      else if (tag === 'polyline' || tag === 'polygon') {
        const p = numbers(attr(c, 'points') ?? '');
        steps = [];
        for (let i = 0; i + 1 < p.length; i += 2) steps.push([i ? 'L' : 'M', p[i], p[i + 1]]);
        if (tag === 'polygon' && steps.length) steps.push(['Z']);
      } else { lose(tag); continue; }
      if (!steps.length) continue;
      const color = (k: 'fill' | 'stroke', none: string | null) => { const x = paint[k] ?? none; if (x === null || x === 'none' || x === 'transparent') return null; if (/^url\(/.test(x)) { lose(`${k} with a pattern`); return null; } return x === 'currentColor' ? paint.color ?? 'black' : x; };
      const scale = Math.sqrt(Math.abs(M[0] * M[3] - M[1] * M[2])), dash = numbers(paint['stroke-dasharray'] === 'none' ? '' : paint['stroke-dasharray'] ?? '');
      const plain = M[0] === 1 && M[1] === 0 && M[2] === 0 && M[3] === 1;
      out.items.push({
        kind: plain ? kind : 'path', steps: steps.map((s) => { const r = [s[0]] as unknown as Step; for (let i = 1; i < s.length; i += 2) { const [x, y] = [s[i] as number, s[i + 1] as number]; (r as unknown[]).push(M[0] * x + M[2] * y + M[4], M[1] * x + M[3] * y + M[5]); } return r; }),
        fill: color('fill', 'black'), stroke: color('stroke', null), fillOpacity: seen * +(paint['fill-opacity'] ?? 1), strokeOpacity: seen * +(paint['stroke-opacity'] ?? 1),
        width: +(paint['stroke-width'] ?? 1) * scale, ...(dash.length && dash.some((x) => x > 0) ? { dash: dash.map((x) => x * scale) } : {}),
        cap: (paint['stroke-linecap'] ?? 'butt') as SvgShape['cap'], join: (paint['stroke-linejoin'] ?? 'miter') as SvgShape['join'], ...(paint['fill-rule'] === 'evenodd' ? { evenOdd: true as const } : {}), ...(round && plain ? { round } : {}),
      });
    }
  };
  walk(root, [1, 0, 0, 1, 0, 0], {}, +(attr(root, 'opacity') ?? 1));
  return out;
}

/** The drawing put in a box `w` by `h`: from its units to the box's. */
export function svgFit(s: Svg, w: number, h: number): Matrix {
  let kx = w / s.view[2], ky = h / s.view[3];
  if (!s.stretch) kx = ky = Math.min(kx, ky);
  return [kx, 0, 0, ky, (w - s.view[2] * kx) / 2 - s.view[0] * kx, (h - s.view[3] * ky) / 2 - s.view[1] * ky];
}

/** A `data:` URL that is read as text and can stand in an attribute: only what must be escaped is. */
export const svgUrl = (svg: string) => `data:image/svg+xml,${svg.replace(/[%#<>"&\n\r\t]|[^\x20-\x7e]/g, (c) => encodeURIComponent(c))}`;

/** A path by its length: where a point of it is and which way it goes there, radians. */
export function pathWalk(steps: Step[]): { length: number; at(s: number): { x: number; y: number; turn: number } } {
  const seg: { x: number; y: number; dx: number; dy: number; from: number; long: number }[] = [];
  let x = 0, y = 0, sx = 0, sy = 0, length = 0;
  const line = (a: number, b: number) => { const dx = a - x, dy = b - y, long = Math.hypot(dx, dy); if (long > 1e-9) { seg.push({ x, y, dx, dy, from: length, long }); length += long; } x = a; y = b; };
  for (const p of steps) {
    if (p[0] === 'M') { x = sx = p[1]; y = sy = p[2]; } else if (p[0] === 'L') line(p[1], p[2]); else if (p[0] === 'Z') line(sx, sy);
    else if (p[0] === 'C') { const [X, Y] = [x, y], q = p as [string, number, number, number, number, number, number]; for (let i = 1; i <= 32; i++) { const t = i / 32, u = 1 - t, a = u * u * u, b = 3 * u * u * t, c = 3 * u * t * t, d = t * t * t; line(a * X + b * q[1] + c * q[3] + d * q[5], a * Y + b * q[2] + c * q[4] + d * q[6]); } }
  }
  return { length, at: (s) => { const g = seg.find((q) => s <= q.from + q.long) ?? seg[seg.length - 1], k = g ? (s - g.from) / g.long : 0; return g ? { x: g.x + g.dx * k, y: g.y + g.dy * k, turn: Math.atan2(g.dy, g.dx) } : { x: 0, y: 0, turn: 0 }; } };
}
/** Words along a line that is not straight, `long` px long when written straight. Black, in the letters of the document. */
export interface Art { text: string; kind: ArtKind; size: number; color: string; bold?: boolean; family?: string; rtl: boolean }
export function artPath(kind: ArtKind, long: number): string {
  const L = long * 1.06, n = (v: number) => String(+v.toFixed(2));
  if (kind === 'wave') { const w = L * 0.93, h = w * 0.13; return `M0 ${n(h)}C${n(w * 0.18)} ${n(-h)} ${n(w * 0.32)} ${n(-h)} ${n(w / 2)} ${n(h)}S${n(w * 0.82)} ${n(3 * h)} ${n(w)} ${n(h)}`; }
  // From the foot of a circle and round it, or two thirds of a half of one.
  if (kind === 'circle') { const r = L / (2 * Math.PI); return `M${n(r)} ${n(2 * r)}A${n(r)} ${n(r)} 0 0 1 ${n(r)} 0A${n(r)} ${n(r)} 0 0 1 ${n(r)} ${n(2 * r)}`; }
  const a = (2 * Math.PI) / 3, r = L / a, w = 2 * r * Math.sin(a / 2), h = r * (1 - Math.cos(a / 2));
  return kind === 'arch' ? `M0 ${n(h)}A${n(r)} ${n(r)} 0 0 1 ${n(w)} ${n(h)}` : `M0 0A${n(r)} ${n(r)} 0 0 0 ${n(w)} 0`;
}
export function artSvg(a: Art, long: number): string {
  const item: SvgText = { kind: 'text', text: a.text, m: [1, 0, 0, 1, 0, 0], size: a.size, family: a.family ?? '', bold: !!a.bold, italic: false, anchor: 'middle', rtl: a.rtl, fill: a.color, opacity: 1, on: { d: artPath(a.kind, long), at: 0.5, art: a.kind } };
  return svgText(fitted({ width: 100, height: 100, view: [0, 0, 100, 100], stretch: false, items: [item], lost: [] }));
}
const n3 = (n: number) => String(+n.toFixed(3));
/** A drawing as SVG again: every shape a path, its curves and its look as they were read. */
export function svgText(s: Svg): string {
  const items = s.items.map((i, k) => {
    if (i.kind === 'image') return `<image width="1" height="1" preserveAspectRatio="none" transform="matrix(${i.m.map((x) => +x.toFixed(5)).join(' ')})" href="${i.href}"/>`;
    if (i.kind === 'text') {
      const [a, b, c, d, x, y] = i.m, plain = a === 1 && !b && !c && d === 1, esc = (t: string) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');
      return `${i.on ? `<defs><path id="p${k}" d="${i.on.d}"/></defs>` : ''}<text ${i.on && plain && !x && !y ? '' : plain && !i.on ? `x="${n3(x)}" y="${n3(y)}"` : `transform="matrix(${i.m.map((v) => +v.toFixed(5)).join(' ')})"`} font-size="${n3(i.size)}"${i.family ? ` font-family="${esc(i.family)}"` : ''}${i.bold ? ' font-weight="bold"' : ''}${i.italic ? ' font-style="italic"' : ''}${i.anchor === 'start' ? '' : ` text-anchor="${i.anchor}"`}${i.rtl ? ' direction="rtl"' : ''} fill="${i.fill}"${i.opacity < 1 ? ` fill-opacity="${n3(i.opacity)}"` : ''}>${i.on ? `<textPath href="#p${k}" startOffset="${n3(i.on.at * 100)}%"${i.on.art ? ` data-pagehtml-art="${i.on.art}"` : ''}>${esc(i.text)}</textPath>` : esc(i.text)}</text>`;
    }
    const more = [i.fill && i.fillOpacity < 1 ? `fill-opacity="${n3(i.fillOpacity)}"` : '', i.evenOdd ? 'fill-rule="evenodd"' : '', ...(i.stroke ? [`stroke="${i.stroke}"`, `stroke-width="${n3(i.width)}"`, i.strokeOpacity < 1 ? `stroke-opacity="${n3(i.strokeOpacity)}"` : '', i.dash ? `stroke-dasharray="${i.dash.map(n3).join(' ')}"` : '', i.cap !== 'butt' ? `stroke-linecap="${i.cap}"` : '', i.join !== 'miter' ? `stroke-linejoin="${i.join}"` : ''] : [])].filter(Boolean).join(' ');
    const look = `fill="${i.fill ?? 'none'}"${more ? ` ${more}` : ''}`, p = i.steps, xs = p.flatMap((x) => x.slice(1).filter((_, k) => !(k % 2)) as number[]), ys = p.flatMap((x) => x.slice(1).filter((_, k) => k % 2) as number[]);
    const x = Math.min(...xs), y = Math.min(...ys), w = Math.max(...xs) - x, h = Math.max(...ys) - y;
    if (i.kind === 'rect') return `<rect x="${n3(x)}" y="${n3(y)}" width="${n3(w)}" height="${n3(h)}"${i.round ? ` rx="${n3(i.round)}"` : ''} ${look}/>`;
    if (i.kind === 'ellipse') return `<ellipse cx="${n3(x + w / 2)}" cy="${n3(y + h / 2)}" rx="${n3(w / 2)}" ry="${n3(h / 2)}" ${look}/>`;
    if (i.kind === 'line') return `<line x1="${n3(p[0][1] as number)}" y1="${n3(p[0][2] as number)}" x2="${n3(p[1][1] as number)}" y2="${n3(p[1][2] as number)}" ${look}/>`;
    return `<path d="${p.map(([c, ...ns]) => c + (ns as number[]).map(n3).join(' ')).join('')}" ${look}/>`;
  });
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${n3(s.width)}" height="${n3(s.height)}" viewBox="${s.view.map(n3).join(' ')}"${s.stretch ? ' preserveAspectRatio="none"' : ''}>${items.join('')}</svg>`;
}

/** The words of a drawing that is nothing but words on a path. */
export const artOf = (s: Svg | null): Art | null => { const i = s?.items.length === 1 ? s.items[0] : undefined; return i?.kind === 'text' && i.on?.art ? { text: i.text, kind: i.on.art, size: i.size, color: i.fill, bold: i.bold, family: i.family, rtl: i.rtl } : null; };

/** What the editor draws, `w` by `h` px with its line in the middle of its edge. */
export type ShapeKind = 'rect' | 'round' | 'ellipse' | 'line' | 'arrow' | 'triangle' | 'star';
const HEAD = 9;
export function shapeSvg(kind: ShapeKind, w: number, h: number): string {
  const look = kind === 'line' || kind === 'arrow' ? 'fill="none" stroke="#1f4e79" stroke-width="2"' : 'fill="#ddebf7" stroke="#1f4e79" stroke-width="1"';
  const star = Array.from({ length: 10 }, (_, i) => { const r = i % 2 ? 0.4 : 1, a = (i * Math.PI) / 5; return `${n3(w / 2 + (w / 2) * r * Math.sin(a))} ${n3(h / 2 - (h / 2) * r * Math.cos(a))}`; }).join('L');
  const inner = kind === 'rect' ? `<rect width="${w}" height="${h}" ${look}/>` : kind === 'round' ? `<rect width="${w}" height="${h}" rx="${n3(Math.min(w, h) / 6)}" ${look}/>` : kind === 'ellipse' ? `<ellipse cx="${w / 2}" cy="${h / 2}" rx="${w / 2}" ry="${h / 2}" ${look}/>`
    : kind === 'triangle' ? `<path d="M0 ${h}L${w / 2} 0L${w} ${h}Z" ${look}/>` : kind === 'star' ? `<path d="M${star}Z" ${look}/>`
      : `<line x1="0" y1="${h / 2}" x2="${kind === 'arrow' ? w - HEAD : w}" y2="${h / 2}" ${look}/>${kind === 'arrow' ? `<path d="M${w - HEAD - 1} ${h / 2 - HEAD / 2}L${w} ${h / 2}L${w - HEAD - 1} ${h / 2 + HEAD / 2}Z" fill="#1f4e79"/>` : ''}`;
  return svgText(fitted(svgOf(`<svg viewBox="0 0 ${w} ${Math.max(h, 1)}">${inner}</svg>`)!));
}
/** The drawing in a box of its own size: what it draws, with its lines whole. Its scale stays. */
function fitted(s: Svg): Svg {
  const k = s.width / s.view[2], xs: number[] = [], ys: number[] = [];
  let pad = 0;
  for (const i of s.items) {
    if (i.kind === 'image') { for (const [u, v] of [[0, 0], [1, 0], [0, 1], [1, 1]]) { xs.push(i.m[0] * u + i.m[2] * v + i.m[4]); ys.push(i.m[1] * u + i.m[3] * v + i.m[5]); } continue; }
    if (i.kind === 'text' && i.on) {
      const walk = pathWalk(pathSteps(i.on.d)), [a, b, c, d, e, f] = i.m;
      // As high as letters are over the path, and as low as they hang.
      for (let q = 0; q <= 40; q++) { const p = walk.at((walk.length * q) / 40); for (const up of [-i.size, i.size * 0.3]) { const u = p.x - Math.sin(p.turn) * up, v = p.y + Math.cos(p.turn) * up; xs.push(a * u + c * v + e); ys.push(b * u + d * v + f); } }
      continue;
    }
    if (i.kind === 'text') { xs.push(i.m[4]); ys.push(i.m[5] - i.size, i.m[5] + i.size * 0.25); continue; }
    // Corners go further out than half a line.
    if (i.stroke) pad = Math.max(pad, (i.width / 2) * (i.kind === 'path' && i.join === 'miter' ? 2 : 1));
    for (const p of i.steps) for (let n = 1; n < p.length; n += 2) { xs.push(p[n] as number); ys.push(p[n + 1] as number); }
  }
  if (!xs.length) return s;
  const x = Math.min(...xs) - pad, y = Math.min(...ys) - pad, w = Math.max(1, Math.max(...xs) + pad - x), h = Math.max(1, Math.max(...ys) + pad - y);
  return { ...s, view: [x, y, w, h], width: w * k, height: h * k };
}
/** A line's width in px of the page is `width`, with the drawing `scale` times its units. `fill`, `stroke`: null for none. */
export interface ShapeLook { fill?: string | null; stroke?: string | null; width?: number; dash?: boolean }
export function shapeLook(s: Svg, scale = 1): Required<ShapeLook> {
  const shapes = s.items.filter((i): i is SvgShape => i.kind !== 'image' && i.kind !== 'text'), lined = shapes.find((i) => i.stroke), filled = shapes.find((i) => i.kind !== 'line' && i.fill && !(lined && !i.stroke && i.fill === lined.stroke)) ?? s.items.find((i): i is SvgText => i.kind === 'text' && !!i.on);
  return { fill: filled?.fill ?? null, stroke: lined?.stroke ?? null, width: lined ? lined.width * scale : 0, dash: !!lined?.dash };
}
/** The drawing with other colors and lines. */
export function restyledSvg(s: Svg, e: ShapeLook, scale = 1): Svg {
  const was = shapeLook(s, scale);
  return fitted({ ...s, items: s.items.map((i) => {
    if (i.kind === 'text' && i.on && e.fill) return { ...i, fill: e.fill };
    if (i.kind === 'image' || i.kind === 'text') return i;
    // The head of an arrow has the color of its line.
    if (!i.stroke && i.fill && was.stroke === i.fill && s.items.some((x) => x.kind !== 'image' && x.kind !== 'text' && x.stroke === i.fill)) return e.stroke ? { ...i, fill: e.stroke } : i;
    const out = { ...i }, open = i.kind === 'line' || !i.steps.some((p) => p[0] === 'Z');
    if (e.fill !== undefined && !open) { out.fill = e.fill; out.fillOpacity = 1; }
    if (e.stroke !== undefined && (e.stroke || !open)) { if (!out.stroke) out.width = 1 / scale; out.stroke = e.stroke; out.strokeOpacity = 1; }
    if (e.width) out.width = e.width / scale;
    if (e.dash !== undefined) { if (e.dash) out.dash = [3 * out.width, 2 * out.width]; else delete out.dash; } else if (out.dash && e.width) out.dash = out.dash.map((d) => d * out.width / i.width);
    return out;
  }) });
}
