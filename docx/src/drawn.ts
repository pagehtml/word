// A drawing of the format (an SVG image) as Word's own shapes: each of its shapes a
// `wps:wsp`, and a group (`wpg:wgp`) of them when there is more than one. shapes.ts reads them back.
import { pathSteps, pathWalk, svgFit, type Matrix, type Step, type Svg, type SvgPicture, type SvgShape, type SvgText } from '../../document/src/svg';
import { type InlineImage } from '../../document/src/model';
import { textWidth } from './chart';
import { colorOf } from './look';
import { halfPoints, labelName, type Label } from './shapes';

const e = (px: number) => Math.round(px * 9525);
const NAMED: [string, number[]][] = [['sysDot', [1, 1]], ['dot', [1, 3]], ['sysDash', [3, 1]], ['dash', [4, 3]], ['lgDash', [8, 3]], ['dashDot', [4, 3, 1, 3]], ['lgDashDot', [8, 3, 1, 3]], ['lgDashDotDot', [8, 3, 1, 3, 1, 3]], ['sysDashDot', [3, 1, 1, 1]], ['sysDashDotDot', [3, 1, 1, 1, 1, 1]]];
const solid = (color: string, opacity: number) => `<a:solidFill><a:srgbClr val="${color}">${opacity < 1 ? `<a:alpha val="${Math.round(opacity * 100000)}"/>` : ''}</a:srgbClr></a:solidFill>`;

/** What goes in `a:graphicData`, and the box its anchor or its line has, px from the corner of the image. */
export function shapesXml(svg: Svg, w: number, h: number, rel: (src: string) => string | undefined): { uri: string; xml: string; x: number; y: number; w: number; h: number } {
  const m = svgFit(svg, w, h), k = Math.sqrt(Math.abs(m[0] * m[3])), P = (x: number, y: number) => [m[0] * x + m[4], m[3] * y + m[5]] as const;
  let id = 1;
  const items = svg.items.flatMap((i) => {
    const s = i.kind === 'image' ? picture(i, m, rel) : i.kind === 'text' ? words(i, m, k) : shape(i, P, k);
    return s ? [s] : [];
  });
  // Nothing is drawn, and it keeps its room.
  if (!items.length) return { uri: 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape', xml: `<wps:wsp><wps:cNvPr id="1" name="Shape 1"/><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${e(w)}" cy="${e(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></wps:spPr><wps:bodyPr/></wps:wsp>`, x: 0, y: 0, w, h };
  const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape', WPG = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup';
  const only = items[0];
  if (items.length === 1 && !only.pic) return { uri: WPS, xml: `<wps:wsp><wps:cNvPr id="1" name="${only.name ?? 'Shape 1'}"/><wps:cNvSpPr/>${only.xml(0, 0)}${only.body ?? '<wps:bodyPr/>'}</wps:wsp>`, x: only.x, y: only.y, w: only.w, h: only.h };
  // A chart has its own room: the boxes of its words are wider than the words, and do not add to it.
  const own = svg.items.some((i) => i.kind === 'text' && !i.on);
  const x0 = own ? 0 : Math.min(...items.map((i) => i.x)), y0 = own ? 0 : Math.min(...items.map((i) => i.y)), W = own ? w : Math.max(...items.map((i) => i.x + i.w)) - x0, H = own ? h : Math.max(...items.map((i) => i.y + i.h)) - y0, size = `<a:off x="0" y="0"/><a:ext cx="${e(W)}" cy="${e(H)}"/><a:chOff x="0" y="0"/><a:chExt cx="${e(W)}" cy="${e(H)}"/>`;
  return { uri: WPG, xml: `<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm>${size}</a:xfrm></wpg:grpSpPr>${items.map((i) => (i.pic ? `<pic:pic><pic:nvPicPr><pic:cNvPr id="${++id}" name="Picture ${id}"/><pic:cNvPicPr/></pic:nvPicPr>${i.pic}${i.xml(x0, y0)}</pic:pic>` : `<wps:wsp><wps:cNvPr id="${++id}" name="${i.name ?? `Shape ${id}`}"/><wps:cNvSpPr/>${i.xml(x0, y0)}${i.body ?? '<wps:bodyPr/>'}</wps:wsp>`)).join('')}</wpg:wgp>`, x: x0, y: y0, w: W, h: H };
}
interface Made { x: number; y: number; w: number; h: number; pic?: string; name?: string; body?: string; xml(dx: number, dy: number): string }

function picture(i: SvgPicture, m: Matrix, rel: (src: string) => string | undefined): Made | undefined {
  const id = rel(i.href);
  if (!id) return undefined;
  const [a, b, c, d, x, y] = i.m, A = [m[0] * a, m[3] * b], C = [m[0] * c, m[3] * d], w = Math.hypot(A[0], A[1]), h = Math.hypot(C[0], C[1]), turn = (Math.atan2(A[1], A[0]) * 180) / Math.PI, over = A[0] * C[1] - A[1] * C[0] < 0;
  const cx = m[0] * x + m[4] + (A[0] + C[0]) / 2, cy = m[3] * y + m[5] + (A[1] + C[1]) / 2;
  return { x: cx - w / 2, y: cy - h / 2, w, h, pic: `<pic:blipFill><a:blip r:embed="${id}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>`, xml: (dx, dy) => `<pic:spPr><a:xfrm${Math.abs(turn) > 0.01 ? ` rot="${Math.round((((turn % 360) + 360) % 360) * 60000)}"` : ''}${over ? ' flipV="1"' : ''}><a:off x="${e(cx - w / 2 - dx)}" y="${e(cy - h / 2 - dy)}"/><a:ext cx="${e(w)}" cy="${e(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` };
}

/** The words, as what a box of Word has. */
function boxOf(i: SvgText, size: number, color: string, family: string, warp = ''): string {
  const esc = (t: string) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;'), half = halfPoints(+(size * 0.75).toFixed(2)), f = family ? `<w:rFonts w:ascii="${esc(family)}" w:hAnsi="${esc(family)}" w:cs="${esc(family)}"/>` : '', on = (t: string) => (i[t as 'bold' | 'italic'] ? (t === 'bold' ? '<w:b/><w:bCs/>' : '<w:i/><w:iCs/>') : '');
  return `<wps:txbx><w:txbxContent><w:p><w:pPr>${i.rtl ? '<w:bidi/>' : ''}<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="${i.anchor === 'middle' ? 'center' : i.anchor === 'end' ? 'right' : 'left'}"/></w:pPr><w:r><w:rPr>${f}${on('bold')}${on('italic')}<w:color w:val="${color}"/><w:sz w:val="${half}"/><w:szCs w:val="${half}"/>${i.rtl ? '<w:rtl/>' : ''}</w:rPr><w:t xml:space="preserve">${esc(i.text)}</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0"${warp ? `><a:prstTxWarp prst="${warp}"><a:avLst/></a:prstTxWarp></wps:bodyPr>` : '/>'}`;
}
const WARPS = { arch: 'textArchUp', valley: 'textArchDown', wave: 'textWave1', circle: 'textCircle' } as const;
/** Words on a path: Word bends them itself, along the nearest of the lines it has. */
function bent(i: SvgText, m: Matrix, k: number): Made {
  const size = i.size * k * Math.hypot(i.m[0], i.m[1]), M = (x: number, y: number): [number, number] => { const [a, b, c, d, e2, f] = i.m, u = a * x + c * y + e2, v = b * x + d * y + f; return [m[0] * u + m[4], m[3] * v + m[5]]; };
  const steps = pathSteps(i.on!.d).map((s) => (s[0] === 'Z' ? s : [s[0], ...Array.from({ length: (s.length - 1) / 2 }, (_, j) => M(s[2 * j + 1] as number, s[2 * j + 2] as number)).flat()]) as Step);
  const way = pathWalk(steps), at = Array.from({ length: 41 }, (_, q) => way.at((way.length * q) / 40)), mid = way.at(way.length / 2);
  const xs = at.flatMap((p) => [p.x, p.x + Math.sin(p.turn) * size]), ys = at.flatMap((p) => [p.y, p.y - Math.cos(p.turn) * size]), x = Math.min(...xs), y = Math.min(...ys), w = Math.max(1, Math.max(...xs) - x), h = Math.max(1, Math.max(...ys) - y);
  const flat = (at[0].y + at[40].y) / 2, warp = WARPS[i.on!.art ?? (Math.hypot(at[0].x - at[40].x, at[0].y - at[40].y) < way.length * 0.1 ? 'circle' : mid.y < flat - size * 0.1 ? 'arch' : mid.y > flat + size * 0.1 ? 'valley' : 'wave')];
  const color = colorOf(i.fill) ?? '000000', family = i.family.split(',')[0].trim().replace(/^['"]|['"]$/g, '').replace(/^.* as /, ''), p = (v: number) => +(v * 0.75).toFixed(2);
  const d = steps.map(([c, ...n]) => c + (n as number[]).map((v, j) => p(v - (j % 2 ? y : x))).join(' ')).join('');
  const said: Label & { at: [number, number]; turn: number } = { text: i.text, size: p(size), color: `#${color.toLowerCase()}`, bold: i.bold, italic: i.italic, ...(family ? { family } : {}), anchor: i.anchor, rtl: i.rtl, on: { d, at: i.on!.at, ...(i.on!.art ? { art: i.on!.art } : {}) }, at: [0, 0], turn: 0 };
  return { x, y, w, h, name: labelName(said), body: boxOf(i, size, color, family, warp), xml: (dx, dy) => `<wps:spPr><a:xfrm><a:off x="${e(x - dx)}" y="${e(y - dy)}"/><a:ext cx="${e(w)}" cy="${e(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></wps:spPr>` };
}

/** Words of a drawing as a text box with nothing round it, about where they are; its name says what they were, for reading them back. */
function words(i: SvgText, m: Matrix, k: number): Made {
  if (i.on) return bent(i, m, k);
  const size = i.size * k * Math.hypot(i.m[0], i.m[1]), w = textWidth(i.text, size, i.bold) + 4, h = size * 1.3, turn = (Math.atan2(i.m[1], i.m[0]) * 180) / Math.PI, X = m[0] * i.m[4] + m[4], Y = m[3] * i.m[5] + m[5], left = i.anchor === 'middle' ? -w / 2 : (i.anchor === 'end') !== i.rtl ? -w : 0;
  // The middle of the box, turned about the start of the words.
  const u = left + w / 2, v = -size * 0.95 + h / 2, a = (turn * Math.PI) / 180, cx = X + u * Math.cos(a) - v * Math.sin(a), cy = Y + u * Math.sin(a) + v * Math.cos(a), x = cx - w / 2, y = cy - h / 2, color = colorOf(i.fill) ?? '000000', family = i.family.split(',')[0].trim().replace(/^['"]|['"]$/g, '').replace(/^.* as /, '');
  const said: Label & { at: [number, number]; turn: number } = { text: i.text, size: +(size * 0.75).toFixed(2), color: `#${color.toLowerCase()}`, bold: i.bold, italic: i.italic, ...(family ? { family } : {}), anchor: i.anchor, rtl: i.rtl, at: [+(X - x).toFixed(2), +(Y - y).toFixed(2)], turn: +turn.toFixed(2) };
  const body = boxOf(i, size, color, family);
  return { x, y, w, h, name: labelName(said), body, xml: (dx, dy) => `<wps:spPr><a:xfrm${Math.abs(turn) > 0.01 ? ` rot="${Math.round((((turn % 360) + 360) % 360) * 60000)}"` : ''}><a:off x="${e(x - dx)}" y="${e(y - dy)}"/><a:ext cx="${e(w)}" cy="${e(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></wps:spPr>` };
}

function shape(i: SvgShape, P: (x: number, y: number) => readonly [number, number], k: number): Made | undefined {
  const steps = i.steps.map((s) => (s[0] === 'Z' ? s : [s[0], ...Array.from({ length: (s.length - 1) / 2 }, (_, j) => P(s[2 * j + 1] as number, s[2 * j + 2] as number)).flat()]) as Step), at: [number, number][] = [];
  for (const s of steps) for (let j = 1; j + 1 < s.length; j += 2) at.push([s[j] as number, s[j + 1] as number]);
  if (!at.length) return undefined;
  const x = Math.min(...at.map((p) => p[0])), y = Math.min(...at.map((p) => p[1])), w = Math.max(...at.map((p) => p[0])) - x, h = Math.max(...at.map((p) => p[1])) - y;
  const fill = i.fill && colorOf(i.fill), stroke = i.stroke && i.width > 0 && colorOf(i.stroke);
  if (!fill && !stroke) return undefined;
  const thick = i.width * k, dash = i.dash?.map((v) => (v * k) / thick), named = dash && NAMED.find(([, d]) => d.length === dash.length && d.every((v, j) => Math.abs(v - dash[j]) < 0.05))?.[0];
  const ln = stroke ? `<a:ln w="${e(thick)}"${i.cap === 'round' ? ' cap="rnd"' : i.cap === 'square' ? ' cap="sq"' : ''}>${solid(stroke, i.strokeOpacity)}${named ? `<a:prstDash val="${named}"/>` : dash ? `<a:custDash>${Array.from({ length: Math.ceil(dash.length / 2) }, (_, j) => `<a:ds d="${Math.round(dash[2 * j] * 100000)}" sp="${Math.round((dash[2 * j + 1] ?? dash[2 * j]) * 100000)}"/>`).join('')}</a:custDash>` : ''}${i.join === 'round' ? '<a:round/>' : i.join === 'bevel' ? '<a:bevel/>' : ''}</a:ln>` : '<a:ln><a:noFill/></a:ln>';
  const paths: Step[][] = [];
  for (const s of steps) if (s[0] === 'M' || !paths.length) paths.push([s]); else paths[paths.length - 1].push(s);
  let geom: string, flip = '';
  if (i.kind === 'rect') geom = i.round && Math.min(w, h) > 0 ? `<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val ${Math.round(Math.min(0.5, (i.round * k) / Math.min(w, h)) * 100000)}"/></a:avLst></a:prstGeom>` : '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>';
  else if (i.kind === 'ellipse') geom = '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>';
  else if (i.kind === 'line' && at.length === 2) { geom = '<a:prstGeom prst="line"><a:avLst/></a:prstGeom>'; flip = `${at[1][0] < at[0][0] ? ' flipH="1"' : ''}${at[1][1] < at[0][1] ? ' flipV="1"' : ''}`; }
  else {
    const pt = (a: number, b: number) => `<a:pt x="${e(a - x)}" y="${e(b - y)}"/>`;
    geom = `<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="${Math.max(1, e(w))}" h="${Math.max(1, e(h))}">${steps.map((s) => (s[0] === 'Z' ? '<a:close/>' : s[0] === 'C' ? `<a:cubicBezTo>${pt(s[1], s[2])}${pt(s[3], s[4])}${pt(s[5], s[6])}</a:cubicBezTo>` : `<a:${s[0] === 'M' ? 'moveTo' : 'lnTo'}>${pt(s[1], s[2])}</a:${s[0] === 'M' ? 'moveTo' : 'lnTo'}>`)).join('')}</a:path></a:pathLst></a:custGeom>`;
  }
  return { x, y, w, h, xml: (dx, dy) => `<wps:spPr><a:xfrm${flip}><a:off x="${e(x - dx)}" y="${e(y - dy)}"/><a:ext cx="${e(w)}" cy="${e(h)}"/></a:xfrm>${geom}${fill && i.kind !== 'line' ? solid(fill, i.fillOpacity) : '<a:noFill/>'}${ln}</wps:spPr>` };
}

/** Where something on the page is, as Word writes it: `x`, `y`: how far in it Word's own box starts, px. */
export function onPageXml(p: NonNullable<InlineImage['place']>, size: string, id: number, x = 0, y = 0): string {
  const at = (from: string, v: number | string, by: number) => `relativeFrom="${from}">${typeof v === 'string' ? `<wp:align>${v}</wp:align>` : `<wp:posOffset>${e(v + by)}</wp:posOffset>`}`;
  return `<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="${Math.max(1, 251658240 + (p.z < 0 ? p.z + 1 : p.z) * 1024 + id)}" behindDoc="${p.z < 0 ? 1 : 0}" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH ${at(p.x.from, p.x.at, x)}</wp:positionH><wp:positionV ${at(p.y.from, p.y.at, y)}</wp:positionV><wp:extent ${size}/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>`;
}
