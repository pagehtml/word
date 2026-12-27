// What Word places beside the text: a picture with an
// anchor, a table with a place of its own (w:tblpPr) and paragraphs in a frame (w:framePr), as
// CSS floats. Lengths are in points. Word lets no text beside a thing where less than an inch is left.

/** The column a thing stands in, from the page's left edge; what its paragraph's indents take of it. `width` is Infinity where the file does not say (a cell). */
export interface Area { width: number; left: number; right: number; page: number; indentLeft: number; indentRight: number; /** The page's height, and its margins above and below. */ high?: number; top?: number; bottom?: number; cell?: true; /** Of a section from right to left. */ rtl?: true }
interface Where { from: string; at?: number; align?: string }
export interface Anchor { wrap: 'square' | 'lines' | 'none'; tight: boolean; text: string; h: Where; v: Where; top: number; right: number; bottom: number; left: number; behind: boolean; /** What it is over among the things of its paragraph, when the file says. */ z?: number; /** The outline the text comes up to, shares of its size; none when it is its box. */ shape?: [number, number][] }

/** Word leaves a line out of a gap narrower than this. */
const LEAST = 72;
const EMU = 12700;
const at = (xml: string, name: string) => xml.match(new RegExp(` ${name}="([^"]*)"`))?.[1];

export function readAnchor(xml: string): Anchor {
  const head = xml.match(/<wp:anchor [^>]*>/)?.[0] ?? '', wrap = xml.match(/<wp:wrap(Square|Tight|Through|TopAndBottom|None)\b[^>]*>/);
  const where = (k: 'H' | 'V'): Where => {
    const p = xml.match(new RegExp(`<wp:position${k} [\\s\\S]*?</wp:position${k}>`))?.[0] ?? '', off = p.match(/<wp:posOffset>\s*(-?\d+)/)?.[1];
    return { from: at(p, 'relativeFrom') ?? (k === 'H' ? 'column' : 'paragraph'), ...(off === undefined ? {} : { at: +off / EMU }), align: p.match(/<wp:align>\s*(\w+)/)?.[1] };
  };
  const dist = (k: string) => +(at(wrap?.[0] ?? '', `dist${k}`) ?? at(head, `dist${k}`) ?? 0) / EMU;
  const corners = [...(xml.match(/<wp:wrapPolygon[\s\S]*?<\/wp:wrapPolygon>/)?.[0] ?? '').matchAll(/<wp:(?:start|lineTo) x="(-?\d+)" y="(-?\d+)"/g)].map((m): [number, number] => [+m[1] / 21600, +m[2] / 21600]);
  const box = corners.every((c) => c.every((v) => v < 0.03 || v > 0.97)) && corners.length < 7;
  return {
    ...(corners.length > 2 && !box ? { shape: corners } : {}),
    wrap: !wrap || wrap[1] === 'None' ? 'none' : wrap[1] === 'TopAndBottom' ? 'lines' : 'square', tight: /^(Tight|Through)$/.test(wrap?.[1] ?? '') && !corners.length,
    text: at(wrap?.[0] ?? '', 'wrapText') ?? 'bothSides', h: where('H'), v: where('V'), top: dist('T'), right: dist('R'), bottom: dist('B'), left: dist('L'),
    behind: at(head, 'behindDoc') === '1' || at(head, 'behindDoc') === 'true', ...(at(head, 'ppZ') ? { z: +at(head, 'ppZ')! } : {}),
  };
}

const pt = (n: number) => (Math.abs(n) < 0.05 ? '0' : `${+n.toFixed(2)}pt`);
const share = (pct: number, px: number) => (!pct ? pt(px) : Math.abs(px) < 0.05 ? `${pct}%` : `calc(${pct}% ${px < 0 ? '-' : '+'} ${pt(Math.abs(px))})`);

export interface Beside { css: string; /** Nothing beside it. */ lines: boolean; /** Word puts it elsewhere on the page. */ moved: boolean; /** Word has text at both its sides. */ both: boolean }

/** A thing `w` wide and `h` high, as Word places it: the float that stands there. `spare`: what of the box around it is not its own (a turn). */
export function beside(a: Anchor, w: number, area: Area, spare = { x: 0, y: 0 }): Beside {
  const { width: W, indentLeft: iL, indentRight: iR } = area, own = W - iL - iR;
  // Where it starts, from its paragraph's left edge: a share of the paragraph's width and a length.
  let pct = 0, px = 0;
  const { from, align } = a.h, off = a.h.at ?? 0, page = from === 'page' && Number.isFinite(W);
  if (align === 'center') { pct = 50; px = -w / 2 + (iR - iL) / 2; }
  else if (align === 'right' || align === 'outside') { pct = 100; px = iR - w + (page ? area.right : 0); }
  else if (align) px = -iL - (page ? area.left : 0);
  else if (page || from === 'leftMargin' || from === 'insideMargin') px = off - area.left - iL;
  else if (from === 'rightMargin' || from === 'outsideMargin') { pct = 100; px = iR + off; }
  else px = off - iL;
  const x = Number.isFinite(own) ? (pct / 100) * own + px : pct === 100 ? Infinity : px;
  // What is left at each side of it.
  const before = pct === 100 && !Number.isFinite(own) ? Infinity : x + iL - a.left, after = Number.isFinite(own) ? own - x - w + iR - a.right : pct === 100 ? 0 : Infinity;
  const right = a.text === 'right' || (a.text !== 'left' && after >= before);
  const lines = a.wrap === 'lines' || (Number.isFinite(own) || pct === 50) && (pct === 50 && !Number.isFinite(own) || (right ? after : before) < LEAST);
  const inText = a.v.from === 'paragraph' || a.v.from === 'line' || a.v.from === 'text';
  const y = inText && a.v.at !== undefined ? Math.max(0, a.v.at) : 0, shape = y - a.top;
  let left = share(pct, px + spare.x), rest = share(100 - pct, -px - w + spare.x);
  if (Number.isFinite(own) && w >= own - 0.5 && lines) left = rest = '0';
  // Up to half a point from the edge it is at the edge.
  if (!lines && Number.isFinite(own)) { if (right && Math.abs(x) < 0.6) left = pt(spare.x); if (!right && Math.abs(own - x - w) < 0.6) rest = pt(spare.x); }
  if (!lines) { if (right) rest = pt(a.right + spare.x); else left = pt(a.left + spare.x); }
  // Text at both its sides: its margins fill the line, and its shape says where the text comes up to.
  const both = !lines && a.text === 'bothSides' && Math.min(before, after) >= LEAST, near = (v: string) => (/^-/.test(v) ? '0' : v);
  let sides = '';
  if (both) { left = share(pct, px + spare.x); rest = share(100 - pct, -px - w + spare.x); sides = `inset(${pt(Math.max(0, shape))} ${near(share(100 - pct, -px - w - a.right))} 0 ${near(share(pct, px - a.left))})`; }
  const by = right ? a.right : -a.left, pc = (v: number) => +(v * 100).toFixed(1);
  // Its outline, moved as far as Word keeps the text from it.
  const outline = !lines && a.shape && !spare.x && !spare.y ? `shape-outside:polygon(${a.shape.map(([u, v]) => { const d = both ? (u < 0.499 ? -a.left : u > 0.501 ? a.right : 0) : by; return `${Math.abs(d) < 0.05 ? `${pc(u)}%` : `calc(${pc(u)}% ${d < 0 ? '-' : '+'} ${pt(Math.abs(d))})`} ${pc(v)}%`; }).join(', ')}) content-box` : undefined;
  const css = [`float:${lines || right ? 'left' : 'right'}`, `margin:${pt(y + spare.y)} ${rest} ${pt(a.bottom + spare.y)} ${left}`, ...(both ? ['--pagehtml-wrap:both'] : []), ...(outline ? [outline] : sides ? [`shape-outside:${sides}`] : shape > 0.05 ? [`shape-outside:inset(${pt(shape)} 0 0 0)`] : [])].join(';');
  return { css, lines, moved: !inText, both };
}

/** The place Word gives a table (w:tblpPr) or a paragraph (w:framePr). */
export function readFrame(tag: string): Anchor {
  const v = (name: string) => tag.match(new RegExp(` w:${name}="([^"]*)"`))?.[1], n = (name: string) => (v(name) === undefined ? undefined : +v(name)! / 20);
  const table = tag.startsWith('<w:tblp'), wrap = v('wrap'), align = v(table ? 'tblpXSpec' : 'xAlign');
  const gap = (name: string, all: string) => n(table ? name : all) ?? 0;
  return {
    wrap: wrap === 'notBeside' || wrap === 'none' ? 'lines' : 'square', tight: false, text: 'bothSides',
    h: { from: { text: 'column', margin: 'margin', page: 'page' }[v('horzAnchor') ?? v('hAnchor') ?? (table ? 'text' : 'text')] ?? 'column', at: n(table ? 'tblpX' : 'x') ?? 0, align },
    v: { from: v(table ? 'vertAnchor' : 'vAnchor') ?? 'margin', at: n(table ? 'tblpY' : 'y') ?? 0 },
    top: gap('topFromText', 'vSpace'), bottom: gap('bottomFromText', 'vSpace'), left: gap('leftFromText', 'hSpace'), right: gap('rightFromText', 'hSpace'), behind: false,
  };
}

/** What is done to a picture itself: cut (shares of 100,000 from each side), turned, mirrored, a line around it. */
export interface Dressed { crop?: [number, number, number, number]; turn?: number; mirror?: [boolean, boolean]; line?: string; fade?: number; grey?: boolean; light?: number; /** Colors the format has no word for. */ lost?: true }
export function dressed(xml: string, scheme: (name: string) => string | undefined): Dressed {
  const src = xml.match(/<a:srcRect [^>]*>/)?.[0] ?? '', cut = (k: string) => Math.max(0, +(at(src, k) ?? 0)) / 1000;
  const crop: Dressed['crop'] = [cut('t'), cut('r'), cut('b'), cut('l')], pr = xml.match(/<pic:spPr[\s\S]*?<\/pic:spPr>/)?.[0] ?? '', frm = pr.match(/<a:xfrm\b[^>]*>/)?.[0] ?? '';
  const turn = (((+(at(frm, 'rot') ?? 0) / 60000) % 360) + 360) % 360, on = (k: string) => /^(1|true)$/.test(at(frm, k) ?? '');
  const ln = pr.match(/<a:ln\b[^>]*>[\s\S]*?<\/a:ln>/)?.[0] ?? '', color = ln.match(/<a:solidFill>\s*<a:srgbClr val="([\da-fA-F]{6})"/)?.[1] ?? scheme(ln.match(/<a:solidFill>\s*<a:schemeClr val="(\w+)"/)?.[1] ?? '');
  const dash = ln.match(/<a:prstDash val="(\w+)"/)?.[1] ?? 'solid', style = /^dbl$/.test(at(ln, 'cmpd') ?? '') ? 'double' : /^(sysDot|dot)$/.test(dash) ? 'dotted' : dash === 'solid' ? 'solid' : 'dashed';
  // What is done to its colors is in its `a:blip`.
  const blip = xml.match(/<a:blip\b[^>]*[^/]>([\s\S]*?)<\/a:blip>/)?.[1] ?? '', lum = blip.match(/<a:lum [^>]*>/)?.[0] ?? '', bright = +(at(lum, 'bright') ?? 0) / 100000, contrast = +(at(lum, 'contrast') ?? 0) / 100000;
  const seen = +(blip.match(/<a:alphaModFix [^>]*amt="(\d+)"/)?.[1] ?? 100000) / 100000, wash = bright > 0 && contrast < 0, fade = seen * (wash ? 1 + contrast : 1);
  const duo = /<a:duotone>/.test(blip), grey = /<a:(grayscl|biLevel)\b/.test(blip) || duo;
  return {
    ...(fade < 1 ? { fade: +Math.max(0, fade).toFixed(3) } : {}), ...(grey ? { grey } : {}), ...(!wash && bright ? { light: +(1 + bright).toFixed(3) } : {}), ...(duo || /<a:(biLevel|clrChange)\b/.test(blip) || (!wash && contrast) ? { lost: true as const } : {}),
    ...(crop.some((c) => c > 0) && crop[0] + crop[2] < 100 && crop[1] + crop[3] < 100 ? { crop } : {}), ...(turn ? { turn } : {}), ...(on('flipH') || on('flipV') ? { mirror: [on('flipH'), on('flipV')] as [boolean, boolean] } : {}),
    ...(color ? { line: `${pt(+(at(ln, 'w') ?? 9525) / EMU)} ${style} #${color.toLowerCase()}` } : {}),
  };
}
export const dressCss = (d: Dressed): string[] => [
  ...(d.crop ? [`object-view-box:inset(${d.crop.map((c) => `${+c.toFixed(3)}%`).join(' ')})`] : []),
  ...(d.turn ? [`rotate:${+d.turn.toFixed(2)}deg`] : []),
  ...(d.mirror ? [`scale:${d.mirror[0] ? -1 : 1} ${d.mirror[1] ? -1 : 1}`] : []),
  ...(d.fade !== undefined ? [`opacity:${d.fade}`] : []),
  ...(d.grey || d.light !== undefined ? [`filter:${[...(d.grey ? ['grayscale(1)'] : []), ...(d.light !== undefined ? [`brightness(${d.light})`] : [])].join(' ')}`] : []),
  ...(d.line ? [`border:${d.line}`] : []),
];
