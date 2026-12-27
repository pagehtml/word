// What an image is, read from its `data:` URL: its type and its own size in pixels.
// The format allows PNG and JPEG, and SVG (svg.ts). A JPEG's size is in its frame header,
// which may come after an EXIF block with a thumbnail, so the URL is decoded in chunks until
// it is found, not whole. Browsers turn a JPEG by its EXIF orientation (CSS Images 3,
// `image-orientation: from-image`), so orientations 5 to 8 swap width and height.

import { withStyle } from './dress';
import { placeCss } from './style';
import { mathWords, type MathEl } from './math';
import { readSvg } from './svg';
import { shareOf, type InlineImage, type Place, type Share, type Tone } from './model';

const B64 = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';
const VALUE = new Int16Array(128).fill(-1);
for (let i = 0; i < 64; i++) VALUE[B64.charCodeAt(i)] = i;

/** Base64 to bytes; characters outside the alphabet (white space, `=`) are skipped. */
export function decodeBase64(s: string): Uint8Array {
  const out = new Uint8Array(Math.floor((s.length * 3) / 4));
  let o = 0, acc = 0, bits = 0;
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i);
    const v = c < 128 ? VALUE[c] : -1;
    if (v < 0) continue;
    acc = (acc << 6) | v;
    bits += 6;
    if (bits >= 8) { bits -= 8; out[o++] = (acc >> bits) & 255; }
  }
  return out.subarray(0, o);
}

/** The bytes of a `data:` URL, or its first ones: about `max` bytes, decoded from the start. */
export function dataUrlBytes(url: string, max = Infinity): Uint8Array {
  const comma = url.indexOf(',');
  if (comma < 0) return new Uint8Array(0);
  const body = url.slice(comma + 1, max === Infinity ? undefined : comma + 1 + Math.ceil(max / 3) * 4);
  return /;base64$/i.test(url.slice(0, comma)) ? decodeBase64(body) : new TextEncoder().encode(decodeURIComponent(body));
}

/** The MIME type a `data:` URL says. */
export const mimeOf = (url: string) => (url.startsWith('data:') ? url.slice(5, url.search(/[;,]/)).toLowerCase() : '');

/** An image to put in a text. Undefined: not one the format has (PNG, JPEG and SVG, in `data:`), or one whose size cannot be read. */
export function newImage(src: string, alt = ''): InlineImage | undefined {
  const i = src.startsWith('data:') ? imageInfo(src) : undefined;
  if (!i || !/^image\/(png|jpeg|svg\+xml)$/.test(i.mime) || !i.width || !i.height) return undefined;
  return { src, mime: i.mime, naturalWidth: i.width, naturalHeight: i.height, width: null, height: null, maxWidth: { pct: 100 }, maxHeight: null, fitPage: true, attrs: [{ name: 'src', value: src }, { name: 'alt', value: alt }, { name: 'style', value: 'max-width: 100%' }] };
}

const attrsOf = (i: InlineImage): NonNullable<InlineImage['attrs']> => i.attrs ?? ((i as { node?: { attrs?: { name: string; value: string }[] } }).node?.attrs ?? [{ name: 'src', value: i.src }]);
/** An equation, as the text holds it. `node`: the one in the file, kept for the writer. */
export function mathImage(math: MathEl, node?: unknown): InlineImage {
  const out: InlineImage = { src: '', mime: 'math', naturalWidth: 0, naturalHeight: 0, width: null, height: null, maxWidth: null, maxHeight: null, fitPage: true, math };
  if (node) Object.defineProperty(out, 'node', { value: node });
  return out;
}
/** The name one picture over two facing pages goes by: each of the two that have it shows what of it is on its page (`data-pagehtml-spread`). */
export const spreadOf = (i: InlineImage): string | undefined => (i.math ? undefined : attrsOf(i).find((a) => a.name === 'data-pagehtml-spread')?.value);
export const withSpread = (i: InlineImage, name: string | null): InlineImage => ({ ...i, attrs: [...attrsOf(i).filter((a) => a.name !== 'data-pagehtml-spread'), ...(name ? [{ name: 'data-pagehtml-spread', value: name }] : [])] });
/** What stands for the image where it is not seen. */
/** The text of a paragraph where it is said elsewhere (a running head, a table of contents, plain text): an equation as words, and no pictures. */
export function saidOf(b: { text: string; runs?: { start: number; image?: InlineImage }[] }): string {
  let k = 0;
  const all = b.runs?.filter((r) => r.image) ?? [];
  return b.text.includes('\ufffc') ? b.text.replace(/\ufffc/g, () => { const m = all[k++]?.image?.math; return m ? mathWords(m) : ''; }) : b.text;
}
export const altOf = (i: InlineImage): string => i.math ? i.math.attrs?.alttext ?? mathWords(i.math) : attrsOf(i).find((a) => a.name === 'alt')?.value ?? '';

/** How much wider and higher the box around a turned thing is than the thing, at each side. */
export function turnedBy(w: number, h: number, deg: number): { x: number; y: number } {
  const a = (deg * Math.PI) / 180, c = Math.abs(Math.cos(a)), s = Math.abs(Math.sin(a));
  return { x: (w * c + h * s - w) / 2, y: (w * s + h * c - h) / 2 };
}

/** Where an image stands: in its line, at a side with the text beside it, or between two lines. */
export type ImagePlace = 'line' | 'left' | 'right' | /** With text at both its sides. */ 'both' | 'between' | 'over' | 'under';
export interface ImageEdit {
  width?: number | null; alt?: string; place?: ImagePlace;
  /** Between it and the text beside it, px. */
  gap?: number;
  /** A line around it, `1pt solid #000`; null: none. */
  border?: string | null;
  /** As wide as it is said to be, wider than its line too. */
  free?: true;
  /** What is cut off it, shares of its own size: top, right, bottom, left. What is left keeps its scale. */
  cut?: [number, number, number, number];
  /** Degrees, clockwise; and whether it is seen in a mirror. */
  turn?: number; mirror?: boolean;
  /** How much of it is seen, 0 to 1; its colors. */
  fade?: number; tone?: Tone;
  /** The outline the text beside it comes up to, shares of it (0 to 1), and how far from it, px; null: its box. */
  shape?: { corners: readonly (readonly [number, number])[]; gap: number } | null;
  /** Where on the page, of one put there (`over`, `under`). */
  at?: Partial<Pick<Place, 'x' | 'y'>>;
}
export const GAP = 12;
const shareCss = (x: Share) => (typeof x === 'number' ? (x ? `${x}px` : '0') : x.px ? `calc(${x.pct}% ${x.px < 0 ? '-' : '+'} ${Math.abs(x.px)}px)` : `${x.pct}%`);
const shapeCss = (s: NonNullable<InlineImage['shape']>) => `polygon(${s.map((p) => p.map(shareCss).join(' ')).join(', ')}) content-box`;
/** How far the text is from a picture with text at both its sides, px, when that does not lean on the width of its line. */
export const gapBeside = (i: InlineImage): number | undefined => { const l = i.margin?.left ?? 0, s = i.shapeSides?.left ?? 0, p = (x: Share) => (typeof x === 'number' ? { pct: 0, px: x } : x), a = p(l), b = p(s); return i.shapeSides && Math.abs(a.pct - b.pct) < 0.001 ? Math.max(0, +(a.px - b.px).toFixed(2)) : undefined; };
/** How far the text is from a picture with text at both its sides. */
const bothGap = (i: InlineImage, width: number, line: number) => { const l = i.margin?.left ?? 0, s = i.shapeSides?.left, of = Number.isFinite(line) ? line : 0; return s === undefined ? GAP : Math.max(0, +(shareOf(l, of) - (i.rotate ? turnedBy(width, 0, i.rotate).x : 0) - shareOf(s, of)).toFixed(3)); };
export const placeOfImage = (i: InlineImage): ImagePlace => (i.place ? (i.place.z < 0 ? 'under' : 'over') : !i.float ? 'line' : i.both ? 'both' : typeof i.margin?.left === 'object' && typeof i.margin.right === 'object' ? 'between' : i.float);

/** The image after an edit: drawn this wide, px, in its own shape or in the one it has now (null: in its own size), at another place, cut, turned. `line`: the width it is in, `page`: the height. */
export function changedImage(i: InlineImage, e: ImageEdit, line = Infinity, page = Infinity): InlineImage {
  let attrs: NonNullable<InlineImage['attrs']> = attrsOf(i).filter((a) => e.alt === undefined || a.name !== 'alt');
  const out: InlineImage = { ...i };
  if (e.alt !== undefined) attrs = [...attrs, { name: 'alt', value: e.alt }];
  if (e.free) { out.maxWidth = null; out.maxHeight = null; attrs = withStyle(attrs, ['max-width: none', 'max-height: none']); }
  if (e.width !== undefined) {
    out.width = e.width;
    out.height = null;
    // One stretched to a shape of its own keeps it.
    if (e.width !== null && typeof i.width === 'number' && i.height !== null && !i.aspectRatio) out.height = +(e.width * i.height / i.width).toFixed(3);
    if (e.width !== null) out.width = +e.width.toFixed(3);
    attrs = withStyle(attrs, [`width: ${out.width === null ? 'auto' : `${out.width}px`}`, `height: ${out.height === null ? 'auto' : `${out.height}px`}`]);
  }
  const num = (n: number) => +n.toFixed(3), css: string[] = [], before = imageSize(i, line, page);
  if (e.cut) {
    const [t, r, b, l] = e.cut.map((v) => Math.max(0, Math.min(0.95, v))), was = i.view ?? [0, 0, 0, 0];
    if (t + b > 0.95 || l + r > 0.95) return i;
    // What is left stays as large as it was: the image is seen through a smaller window.
    const w = num(before.width * (1 - l - r) / (1 - was[1] - was[3])), h = num(before.height * (1 - t - b) / (1 - was[0] - was[2])), none = !(t || r || b || l);
    if (none) delete out.view; else out.view = [t, r, b, l];
    Object.assign(out, { width: w, height: h });
    delete out.aspectRatio;
    css.push(`object-view-box: ${none ? 'none' : `inset(${[t, r, b, l].map((v) => `${num(v * 100)}%`).join(' ')})`}`, `width: ${w}px`, `height: ${h}px`, 'aspect-ratio: auto');
  }
  if (e.turn !== undefined) {
    const turn = ((e.turn % 360) + 360) % 360;
    if (turn) out.rotate = num(turn); else delete out.rotate;
    css.push(`rotate: ${turn ? `${num(turn)}deg` : 'none'}`);
  }
  if (e.mirror !== undefined) {
    const y = !!i.mirror?.y;
    if (e.mirror || y) out.mirror = { x: e.mirror, y }; else delete out.mirror;
    css.push(`scale: ${e.mirror || y ? `${e.mirror ? -1 : 1} ${y ? -1 : 1}` : 'none'}`);
  }
  if (e.fade !== undefined) {
    const f = Math.max(0, Math.min(1, e.fade));
    if (f < 1) out.fade = num(f); else delete out.fade;
    css.push(`opacity: ${num(f)}`);
  }
  if (e.tone) {
    const { grey, light } = e.tone, says = [...(grey ? [`grayscale(${num(grey)})`] : []), ...(light !== 1 ? [`brightness(${num(light)})`] : [])].join(' ');
    if (says) out.tone = { grey: num(grey), light: num(light) }; else delete out.tone;
    css.push(`filter: ${says || 'none'}`);
  }
  if (e.border !== undefined) {
    const m = /^([\d.]+)(px|pt) (solid|double|dashed|dotted) (.+)$/.exec(e.border ?? '');
    if (m) {
      // As browsers draw it: whole pixels, and at least one.
      const side = { width: Math.max(1, Math.floor(+m[1] * (m[2] === 'pt' ? 96 / 72 : 1))), color: m[4], ...(m[3] === 'solid' ? {} : { style: m[3] as 'double' }) };
      out.border = { top: side, right: side, bottom: side, left: side };
    } else delete out.border;
    css.push(`border: ${m ? e.border : 'none'}`);
  }
  const to = e.place ?? placeOfImage(i);
  if (to === 'over' || to === 'under') {
    if (e.place || e.at) {
      const was = i.place ?? { x: { from: 'column', at: 0 }, y: { from: 'paragraph', at: 0 }, z: 0 };
      out.place = { x: e.at?.x ?? was.x, y: e.at?.y ?? was.y, z: to === 'under' ? Math.min(was.z, -1) : Math.max(was.z, 0) };
      // It takes no room: no margins, and as large as it is said to be.
      css.push(...(i.float ? ['float: none'] : []), ...(i.margin ? ['margin: 0'] : []), ...(i.shapeTop || i.shape || i.shapeSides ? ['shape-outside: none'] : []), ...(i.both ? ['--pagehtml-wrap: none'] : []), ...placeCss(out.place));
      delete out.both; delete out.shapeSides; delete out.float; delete out.margin; delete out.shapeTop; delete out.shape;
    }
  } else if (e.place !== undefined || e.gap !== undefined || out.rotate !== i.rotate || (css.length || e.width !== undefined) && (i.rotate || placeOfImage(i) === 'between' || i.both)) {
    // A turned one takes the room of the box around it, which CSS leaves to its margins.
    const size = imageSize(out, line, page), at = e.place ?? placeOfImage(i), old = i.rotate ? turnedBy(before.width, before.height, i.rotate) : { x: 0, y: 0 }, now = out.rotate ? turnedBy(size.width, size.height, out.rotate) : { x: 0, y: 0 };
    const was = placeOfImage(i), own = (v: Share | undefined, spare: number) => (typeof v === 'number' ? v - spare : 0), m = i.margin;
    const top = own(m?.top, old.y), bottom = own(m?.bottom, old.y), gap = e.gap ?? (was === 'left' ? own(m?.right, old.x) : was === 'right' ? own(m?.left, old.x) : was === 'between' ? Math.max(top, bottom) : was === 'both' ? bothGap(i, before.width, line) : GAP);
    if (i.place) { delete out.place; css.push('position: static', 'z-index: auto'); }
    const stays = at === was && e.gap === undefined, edge = (out.border?.left?.width ?? 0) + (out.border?.right?.width ?? 0), half = { pct: 50, px: num(-(size.width + edge) / 2) };
    // At the side it stands at it keeps what it had; in a line it had none of these.
    const whole = size.width + edge + 2 * now.x, over = i.margin?.left, from: { pct: number; px: number } = was !== 'both' || over === undefined ? { pct: 50, px: -whole / 2 } : typeof over === 'number' ? { pct: 0, px: over - old.x } : over.pct === 50 ? { pct: 50, px: -whole / 2 } : { pct: over.pct, px: over.px - old.x };
    // With text at both its sides its margins fill the line, and its shape is as far from it as the text.
    const sideShare = (pct: number, px: number): Share => (pct ? { pct, px: num(px) } : num(px)), rest = 100 - from.pct;
    const box = at === 'both' ? { top: num((stays ? top : 0) + now.y), bottom: num((stays ? bottom : 0) + now.y), left: sideShare(from.pct, from.px + now.x), right: sideShare(rest, -from.px - whole + now.x) }
      : at === 'between' ? { top: num((stays ? top : gap) + now.y), right: half, bottom: num((stays ? bottom : gap) + now.y), left: half }
      : at === 'line' ? { top: num((was === 'line' ? top : 0) + now.y), right: num((was === 'line' ? own(m?.right, old.x) : 0) + now.x), bottom: num((was === 'line' ? bottom : 0) + now.y), left: num((was === 'line' ? own(m?.left, old.x) : 0) + now.x) }
        : { top: num((was === at ? top : 0) + now.y), bottom: num((was === at ? bottom : 0) + now.y), left: num((at === 'right' ? gap : was === at ? own(m?.left, old.x) : 0) + now.x), right: num((at === 'left' ? gap : was === at ? own(m?.right, old.x) : 0) + now.x) };
    if (at === 'line' || at === 'between') delete out.shape;
    if (at === 'both') { out.both = true; out.shapeSides = { left: sideShare(from.pct, from.px - gap), right: sideShare(rest, -from.px - whole - gap) }; } else { delete out.both; delete out.shapeSides; }
    if (at === 'line') { delete out.float; delete out.shapeTop; } else { out.float = at === 'right' ? 'right' : 'left'; if (at !== was) delete out.shapeTop; }
    if (Object.values(box as Record<string, Share>).some((x) => x !== 0)) out.margin = box; else delete out.margin;
    const said = shareCss;
    css.push(`float: ${out.float ?? 'none'}`, `margin: ${said(box.top)} ${said(box.right)} ${said(box.bottom)} ${said(box.left)}`, ...(at === 'both' && !out.shape ? [`shape-outside: inset(${out.shapeTop ? `${out.shapeTop}px` : '0'} ${shareCss(out.shapeSides!.right)} 0 ${shareCss(out.shapeSides!.left)})`] : (i.shapeTop && !out.shapeTop) || (i.shape && !out.shape) || i.shapeSides ? ['shape-outside: none'] : []), ...(out.both !== i.both ? [`--pagehtml-wrap: ${out.both ? 'both' : 'none'}`] : []));
  }
  // An outline is of the picture as it was drawn when it was made.
  if (e.shape !== undefined || (out.shape && (e.cut || e.turn !== undefined || e.mirror !== undefined))) {
    delete out.shape;
    if (e.shape && out.float && placeOfImage(out) !== 'between') {
      const dx = out.float === 'left' ? e.shape.gap : -e.shape.gap, { gap } = e.shape;
      out.shape = e.shape.corners.map(([x, y]) => [{ pct: num(x * 100), px: num(out.both ? (x < 0.499 ? -gap : x > 0.501 ? gap : 0) : dx) }, { pct: num(y * 100), px: 0 }] as const);
    }
    css.push(`shape-outside: ${out.shape ? shapeCss(out.shape) : out.both ? `inset(${out.shapeTop ? `${out.shapeTop}px` : '0'} ${shareCss(out.shapeSides?.right ?? 0)} 0 ${shareCss(out.shapeSides?.left ?? 0)})` : 'none'}`);
  }
  if (css.length) attrs = withStyle(attrs, css);
  out.attrs = attrs;
  return out;
}

export interface ImageInfo { mime: 'image/png' | 'image/jpeg' | string; width: number; height: number }

/** Type and size of an image in a `data:` URL; width and height 0 when it cannot be read. */
export function imageInfo(url: string): ImageInfo {
  const said = mimeOf(url);
  if (said === 'image/svg+xml') { const s = readSvg(url); return { mime: said, width: s?.width ?? 0, height: s?.height ?? 0 }; }
  for (let max = 4096; ; max *= 4) {
    const b = dataUrlBytes(url, max);
    const whole = max * 4 > url.length;
    if (b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4e && b[3] === 0x47) {
      const v = new DataView(b.buffer, b.byteOffset, b.byteLength);
      return b.length >= 24 ? { mime: 'image/png', width: v.getUint32(16), height: v.getUint32(20) } : { mime: 'image/png', width: 0, height: 0 };
    }
    if (b[0] === 0xff && b[1] === 0xd8) {
      const j = jpegSize(b);
      if (j) return { mime: 'image/jpeg', ...j };
      if (whole) return { mime: 'image/jpeg', width: 0, height: 0 };
      continue;
    }
    return { mime: said, width: 0, height: 0 };
  }
}

/** A JPEG's frame size and EXIF orientation, from the markers before its first frame; null when they are past `b`. */
function jpegSize(b: Uint8Array): { width: number; height: number } | null {
  const v = new DataView(b.buffer, b.byteOffset, b.byteLength);
  let orientation = 1;
  for (let p = 2; p + 4 <= b.length;) {
    if (b[p] !== 0xff) { p++; continue; }
    const m = b[p + 1];
    if (m === 0xff) { p++; continue; }
    if (m === 0xd8 || m === 0x01 || (m >= 0xd0 && m <= 0xd7)) { p += 2; continue; }
    const len = v.getUint16(p + 2);
    if (m === 0xe1 && p + 4 + len <= b.length) orientation = exifOrientation(b.subarray(p + 4, p + 2 + len)) ?? orientation;
    // SOF0 to SOF15, but DHT (C4), JPG (C8) and DAC (CC).
    if (m >= 0xc0 && m <= 0xcf && m !== 0xc4 && m !== 0xc8 && m !== 0xcc) {
      if (p + 9 > b.length) return null;
      const height = v.getUint16(p + 5), width = v.getUint16(p + 7);
      return orientation >= 5 && orientation <= 8 ? { width: height, height: width } : { width, height };
    }
    p += 2 + len;
  }
  return null;
}

/** Tag 0x0112 of the first IFD of an APP1 "Exif" block. */
function exifOrientation(a: Uint8Array): number | null {
  if (a.length < 14 || String.fromCharCode(a[0], a[1], a[2], a[3]) !== 'Exif') return null;
  const t = a.subarray(6);
  const v = new DataView(t.buffer, t.byteOffset, t.byteLength);
  const le = t[0] === 0x49;
  const u16 = (o: number) => v.getUint16(o, le), u32 = (o: number) => v.getUint32(o, le);
  const ifd = u32(4);
  if (ifd + 2 > t.length) return null;
  for (let i = 0, n = u16(ifd); i < n; i++) {
    const e = ifd + 2 + 12 * i;
    if (e + 12 > t.length) return null;
    if (u16(e) === 0x0112) return u16(e + 8);
  }
  return null;
}

/**
 * A JPEG's frame as stored, for a writer that embeds it as it is (a PDF): its size before the
 * EXIF turn, its components (1 gray, 3 color, 4 CMYK), whether an Adobe marker says its CMYK
 * is inverted, and the EXIF orientation (1 to 8). Null when there is no frame.
 */
export function jpegFrame(b: Uint8Array): { width: number; height: number; components: number; adobe: boolean; orientation: number } | null {
  const v = new DataView(b.buffer, b.byteOffset, b.byteLength);
  let orientation = 1, adobe = false;
  for (let p = 2; p + 4 <= b.length;) {
    if (b[p] !== 0xff) { p++; continue; }
    const m = b[p + 1];
    if (m === 0xff) { p++; continue; }
    if (m === 0xd8 || m === 0x01 || (m >= 0xd0 && m <= 0xd7)) { p += 2; continue; }
    const len = v.getUint16(p + 2);
    if (m === 0xe1 && p + 4 + len <= b.length) orientation = exifOrientation(b.subarray(p + 4, p + 2 + len)) ?? orientation;
    if (m === 0xee && len >= 7 && String.fromCharCode(...b.subarray(p + 4, p + 9)) === 'Adobe') adobe = true;
    if (m >= 0xc0 && m <= 0xcf && m !== 0xc4 && m !== 0xc8 && m !== 0xcc) {
      if (p + 10 > b.length) return null;
      return { height: v.getUint16(p + 5), width: v.getUint16(p + 7), components: b[p + 9], adobe, orientation: orientation >= 1 && orientation <= 8 ? orientation : 1 };
    }
    p += 2 + len;
  }
  return null;
}

/**
 * An image's size on the page, as CSS 2.1 computes a replaced element
 * (§10.3.2, §10.4, §10.6.2, §10.7): a width or height that is auto comes from the other one
 * and the image's own ratio (or its aspect-ratio), or from its own size in px; max-width
 * and max-height then apply, keeping the ratio only when both were auto.
 * Last, the format's own rule: an image taller than `maxHeight` (the page's content box,
 * less what its line has below the baseline) is shrunk to it, the ratio kept.
 * `fitPage` false: one the page holds in no line.
 */
export function imageSize(img: InlineImage, lineWidth: number, pageHeight: number): { width: number; height: number } {
  // What is cut off is no part of its own size (CSS Images 5, `object-view-box`).
  const nw = img.naturalWidth * (img.view ? 1 - img.view[1] - img.view[3] : 1), nh = img.naturalHeight * (img.view ? 1 - img.view[0] - img.view[2] : 1);
  const ratio = img.aspectRatio ?? (nw && nh ? nw / nh : 0);
  const pct = (v: number | { pct: number; px?: number } | null, none: number) => (v === null ? none : typeof v === 'number' ? v : Math.min(v.px ?? Infinity, (v.pct / 100) * lineWidth));
  const cssW = img.width === null ? null : pct(img.width, 0);
  const maxW = pct(img.maxWidth, Infinity), maxH = img.maxHeight ?? Infinity;
  let w: number, h: number;
  if (cssW === null && img.height === null) {
    // The table of §10.4 for both auto, without minimums: the smaller scale wins.
    w = nw; h = img.aspectRatio ? nw / img.aspectRatio : nh;
    const k = Math.min(1, w > maxW ? maxW / w : 1, h > maxH ? maxH / h : 1);
    w *= k; h *= k;
  } else if (img.height === null) {
    w = Math.min(cssW!, maxW);
    h = Math.min(ratio ? w / ratio : nh, maxH);
  } else if (cssW === null) {
    h = Math.min(img.height, maxH);
    w = Math.min(ratio ? h * ratio : nw, maxW);
  } else {
    w = Math.min(cssW, maxW);
    h = Math.min(img.height, maxH);
  }
  if (img.fitPage && h > pageHeight) { w *= pageHeight / h; h = pageHeight; }
  return { width: w, height: h };
}

/** An image's box: what the line has of it, and the image in it (inside its border), px from the box's top left. */
export interface ImageBox { width: number; height: number; image: { x: number; y: number; width: number; height: number } }

/** An image with its border and its margins (CSS 2.1 §10.8: its margin box stands on the line). */
export function imageBox(img: InlineImage, lineWidth: number, pageHeight: number): ImageBox {
  const m = img.margin, b = img.border, side = (k: 'top' | 'right' | 'bottom' | 'left') => (m ? shareOf(m[k], lineWidth) : 0) + (b?.[k]?.width ?? 0);
  const x = side('left'), y = side('top'), right = side('right'), bottom = side('bottom');
  const image = imageSize(img, lineWidth, pageHeight - Math.max(0, y + bottom));
  return { width: x + image.width + right, height: y + image.height + bottom, image: { x, y, ...image } };
}
/** A float's outline (`shape-outside`), corners in px from its margin box's top left. */
export const shapeIn = (s: NonNullable<InlineImage['shape']>, image: ImageBox['image']): [number, number][] => s.map(([x, y]) => [image.x + shareOf(x, image.width), image.y + shareOf(y, image.height)]);
/** An image that is drawn as it is, in a box of its own size. */
export const isPlain = (i: InlineImage) => !i.margin && !i.border && !i.view && !i.rotate && !i.mirror && i.fade === undefined && !i.tone;
