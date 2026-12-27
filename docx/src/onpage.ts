// What Word draws or puts on the page: before the document is read, each shape becomes a
// picture (an SVG of its own in the file) and each text box paragraphs of the text around it, between
// two signs, which become a `div` when the document is HTML (boxesInPlace). Shapes: shapes.ts.
import { svgUrl } from '../../document/src/svg';
import { beside, readAnchor, type Anchor, type Area } from './beside';
import { deep, draw, isBox, isKnown, kid, overWhite, readDrawing, readVml, treeOf, vmlLength, vmlStyle, type Item, type Others, type Paints, type X } from './shapes';
import { chartItems, smartLabels } from './chart';
import type { Zip } from './zip';

const EMU = 12700, BOX_OPEN = '\ue034', BOX_CLOSE = '\ue035';
export { BOX_CLOSE };
/** Around a box in the document: what is between is not the text it stands in. */
export const BOX_MARK = '<!--tb-->', BOX_END = '<!--/tb-->';
/** The document without the boxes put in it. */
export const withoutBoxes = (xml: string) => xml.replace(/<!--tb-->[\s\S]*?<!--\/tb-->/g, '');
/** Where they are. */
export const boxRanges = (xml: string): [number, number][] => [...xml.matchAll(/<!--tb-->[\s\S]*?<!--\/tb-->/g)].map((m) => [m.index, m.index + m[0].length]);
export const boxAt = (inner: string): number | undefined => { const m = inner.match(/\ue034(\d+)/); return m ? +m[1] : undefined; };

export interface TextBox {
  anchor: Anchor; w: number; h: number;
  /** The part of the whole it is, once it is on the page; none: all of it. */
  part?: { x: number; y: number; w: number; h: number };
  /** Its look, and whether it stands on the page whatever its anchor says. */
  css: string[]; placed: boolean; z?: number;
  /** In a line of text: beside the edge its paragraph is aligned to; and whether that paragraph holds nothing else. */
  inline?: true; alone?: true;
  /** One of a run of boxes, as Word says it. */
  link?: NonNullable<Item['text']>['link'];
  head: boolean;
}
export interface OnPage { charts: number; diagrams: number; lost: string[]; boxes: TextBox[]; shapes: number; unknown: number; arts: number; inCells: number; /** Things of a group that are not in the document, and those whose saved picture is. */ missing: Others['missing']; stood: number; /** Of the missing, those in no group. */ lone: number; /** Boxes of one run of text, and those Word links in another order than the document's. */ runs: number; apart: number }

const pt = (v: number) => (Math.abs(v) < 0.05 ? '0' : `${+v.toFixed(2)}pt`);
/** The CSS that puts something on the page as Word does: all of what the anchor is for, or a part of it. */
export function placeCss(a: Anchor, w: number, h: number, area: Area, part = { x: 0, y: 0, w, h }, z = a.behind ? -1 : 0): string {
  const whole = Math.abs(2 * part.x + part.w - w) < 0.1 && part.w < w + 8, tall = Math.abs(2 * part.y + part.h - h) < 0.1 && part.h < h + 8, across = area.page - area.left - area.right;
  let from = { margin: 'margin', page: 'page', leftMargin: 'page', rightMargin: 'page', insideMargin: 'page', outsideMargin: 'page' }[a.h.from] ?? 'column', align = ({ inside: 'left', outside: 'right' } as Record<string, string>)[a.h.align ?? ''] ?? a.h.align;
  if (area.cell) from = 'column';
  let x: string, y: string;
  const say = (f: string, own: string, v: string) => (f === own ? v : `${f} ${v}`), side = /^(left|inside)Margin$/.test(a.h.from) ? [0, area.left] : /^(right|outside)Margin$/.test(a.h.from) ? [area.page - area.right, area.right] : undefined;
  const room = side ? side[1] : from === 'column' ? area.width : from === 'margin' ? across : area.page, base = side && !area.cell ? side[0] : 0;
  if (align && whole && !(side && !area.cell)) x = say(from, 'column', align);
  else x = say(from, 'column', pt(base + (align && Number.isFinite(room) ? (align === 'center' ? (room - w) / 2 : align === 'right' ? room - w : 0) : a.h.at ?? 0) + part.x));
  const high = area.high ?? 842, [mt, mb] = [area.top ?? 72, area.bottom ?? 72], vSide = a.v.from === 'topMargin' || a.v.from === 'insideMargin' ? [0, mt] : a.v.from === 'bottomMargin' || a.v.from === 'outsideMargin' ? [high - mb, mb] : undefined;
  const vFrom = area.cell ? 'paragraph' : vSide ? 'page' : a.v.from === 'page' ? 'page' : a.v.from === 'margin' ? 'margin' : 'paragraph', vAlign = ({ inside: 'top', outside: 'bottom' } as Record<string, string>)[a.v.align ?? ''] ?? a.v.align;
  const vRoom = vSide ? vSide[1] : vFrom === 'page' ? high : high - mt - mb;
  if (vAlign && vFrom !== 'paragraph' && tall && !vSide) y = `${vFrom} ${vAlign}`;
  else y = say(vFrom, 'paragraph', pt((vSide && !area.cell ? vSide[0] : 0) + (vAlign && vFrom !== 'paragraph' ? (vAlign === 'center' ? (vRoom - h) / 2 : vAlign === 'bottom' ? vRoom - h : 0) : a.v.at ?? 0) + part.y));
  return ['position:absolute', `--pagehtml-place-x:${x}`, `--pagehtml-place-y:${y}`, ...(z ? [`z-index:${z}`] : [])].join(';');
}

/** The style of a box where it stands: `align` of its paragraph, and the space above and below it, points. */
export function boxCss(b: TextBox, area: Area, align = 'left', space = { before: 0, after: 0 }): { css: string; moved: boolean; both: boolean; lines: boolean } {
  const a: Anchor = b.inline ? { ...b.anchor, h: { from: 'column', align } } : b.anchor, part = b.part, none = { moved: false, both: false, lines: false };
  if (b.placed || b.head || a.wrap === 'none') return { css: [placeCss(a, b.w, b.h, area, part, b.z), ...b.css].join(';'), ...none };
  const at = beside(part ? { ...a, h: { ...a.h, ...(a.h.at === undefined ? {} : { at: a.h.at + part.x }) }, v: { ...a.v, ...(a.v.at === undefined ? {} : { at: a.v.at + part.y }) } } : a, part?.w ?? b.w, area);
  const css = b.alone && (space.before || space.after) ? at.css.replace(/margin:(\S+) (calc\([^)]*\)|\S+) (\S+) /, (_m, t: string, r: string, bo: string) => `margin:${pt(parseFloat(t) + space.before)} ${r} ${pt(parseFloat(bo) + space.after)} `) : at.css;
  return { ...at, css: [css, ...b.css].join(';') };
}

/** Two boxes at the two sides of the column whose own room meets: Word lets the space around one overlap that of the other, and floats do not. */
export function sideBySide(a: string, b: string): [string, string] | undefined {
  const read = (css: string) => {
    const m = /^float:(left|right);margin:(\S+) (calc\(100% - ([\d.]+)pt\)|\S+) (\S+) (calc\(100% - ([\d.]+)pt\)|\S+?);/.exec(css), len = (v: string | undefined) => (v === '0' ? 0 : /^-?[\d.]+pt$/.test(v ?? '') ? parseFloat(v!) : undefined);
    const w = /;width:([\d.]+)pt/.exec(css)?.[1], pad = /;padding:(\S+) (\S+) (\S+) ([^;\s]+)/.exec(css), line = /;border:([\d.]+)pt/.exec(css)?.[1];
    return m && w && !css.includes('--pagehtml-wrap:both') ? { side: m[1], top: m[2], right: m[3], far: m[4] ?? m[7], foot: m[5], left: m[6], rest: css.slice(m[0].length), r: len(m[3]), l: len(m[6]), w: +w + (len(pad?.[2]) ?? 0) + (len(pad?.[4]) ?? 0) + 2 * +(line ?? 0) } : undefined;
  };
  const x = read(a), y = read(b);
  if (!x || !y || x.side === y.side) return undefined;
  const [l, r] = x.side === 'left' ? [x, y] : [y, x];
  // The right one is held from the left edge: `100% - far` is what is left past it.
  if (l.l === undefined || l.r === undefined || r.l === undefined || r.far === undefined || /^calc/.test(r.left)) return undefined;
  const gap = +r.far - r.w - (l.l + l.w);
  if (gap < 0 || gap >= l.r + r.l) return undefined;
  const half = `${+(gap / 2).toFixed(2)}pt`, say = (q: typeof x, right: string, left: string) => `float:${q.side};margin:${q.top} ${right} ${q.foot} ${left};${q.rest}`;
  const left = say(l, half, l.left), right = say(r, r.right, half);
  return x === l ? [left, right] : [right, left];
}

/** The boxes as elements of their own, in the finished HTML. */
export function boxesInPlace(html: string, css: (n: number) => string): string {
  const inTags = '(?:<(?!/?(?:p|h[1-6]|t[dhr]|table|div|[uo]l|li|aside)\\b)[^>]*>)*';
  // A box right after another, with nothing between them, stands beside it where Word has room for both.
  let end = -1, last = '';
  const styles = new Map<string, string>();
  const beside = (k: string, from: number, to: number) => {
    let own = css(+k);
    if (from === end) { const pair = sideBySide(styles.get(last)!, own); if (pair) { styles.set(last, pair[0]); own = pair[1]; } }
    end = to; last = k; styles.set(k, own);
  };
  const box = new RegExp(`<(p|h[1-6])(?: [^>]*)?>${inTags}${BOX_OPEN}(\\d+)${inTags}</\\1>([\\s\\S]*?)<(p|h[1-6])(?: [^>]*)?>${inTags}${BOX_CLOSE}${inTags}</\\4>`, 'g');
  for (const m of html.matchAll(box)) if (m[3].trim()) beside(m[2], m.index!, m.index! + m[0].length);
  return html.replace(box, (_all, _t, k: string, inner: string) => (inner.trim() ? `<div style="${styles.get(k)}">${inner}</div>` : ''))
    .replace(/<(p|h[1-6])(?: [^>]*)?>(?:<[^/>][^>]*>)*[\ue034\ue035]\d*(?:<\/[^>]*>)*?<\/\1>/g, '').replace(/[\ue034\ue035]\d*/g, '');
}

/** The element that starts at `from`: where it ends. */
function endOf(xml: string, name: string, from: number): number {
  const re = new RegExp(`<${name}(?=[ >/])[^>]*?(/?)>|</${name}>`, 'g');
  re.lastIndex = from;
  let depth = 0;
  for (let m; (m = re.exec(xml)); ) { if (m[0][1] === '/') depth--; else if (!m[1]) depth++; if (depth <= 0) return m.index + m[0].length; }
  return xml.length;
}

const REL = /<Relationship [^>]*>/g;
/** Reads the drawings of the document, its headers and footers, and puts what the converter reads in their place. */
export function putOnPage(zip: Zip, theme: Paints): OnPage {
  const out: OnPage = { charts: 0, diagrams: 0, lost: [], boxes: [], shapes: 0, unknown: 0, arts: 0, inCells: 0, missing: [], stood: 0, lone: 0, runs: 0, apart: 0 };
  let files = 0, used = false;
  for (const name of zip.names.filter((f) => /^word\/(document|header\d*|footer\d*)\.xml$/.test(f)).sort()) {
    const xml = zip.text(name)!, relsName = name.replace(/([^/]+)$/, '_rels/$1.rels');
    if (!/<wps:|<wpg:|<wpc:|<v:|<c:chart |<dgm:relIds/.test(xml)) continue;
    const rels = zip.text(relsName) ?? '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>', targets = new Map([...rels.matchAll(REL)].map((m) => [m[0].match(/ Id="([^"]*)"/)?.[1], m[0].match(/ Target="([^"]*)"/)?.[1]]));
    const after = new Set([...xml.matchAll(/mso-next-textbox:\s*#([^;"'\s]+)/g)].map((m) => m[1]));
    const types = new Map([...xml.matchAll(/<v:shapetype [^>]*>/g)].map((m) => { const x = treeOf(`${m[0].replace(/\/?>$/, '')}/>`).kids[0]; return [x.a.id, x] as const; }));
    const head = name !== 'word/document.xml';
    let more = '';
    const picture = (rel: string) => {
      const t = targets.get(rel), ext = t?.match(/\.(png|jpe?g)$/i)?.[1].toLowerCase(), b = t && ext ? zip.bin(t.startsWith('/') ? t.slice(1) : `word/${t}`) : undefined;
      return b && `data:image/${ext === 'png' ? 'png' : 'jpeg'};base64,${base64(b)}`;
    };
    const put = (svg: string) => { const id = `ppsvg${++files}`; zip.set(`word/media/${id}.svg`, svg); more += `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${id}.svg"/>`; used = true; return id; };
    /** A picture in the text: `a` as Word writes an anchor, or in the line. */
    const drawing = (rel: string, w: number, h: number, a: Anchor | undefined, alt: string, crop?: number[], turn = 0) => {
      const ext = `<wp:extent cx="${Math.round(w * EMU)}" cy="${Math.round(h * EMU)}"/>`, src = crop ? `<a:srcRect t="${Math.round(crop[0] * 1e5)}" r="${Math.round(crop[1] * 1e5)}" b="${Math.round(crop[2] * 1e5)}" l="${Math.round(crop[3] * 1e5)}"/>` : '';
      const pic = `<wp:docPr id="1" name="" descr="${alt}"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="${rel}"/>${src}</pic:blipFill><pic:spPr><a:xfrm${turn ? ` rot="${Math.round(turn * 60000)}"` : ''}/></pic:spPr></pic:pic></a:graphicData></a:graphic>`;
      if (!a) return `<w:drawing><wp:inline>${ext}${pic}</wp:inline></w:drawing>`;
      const where = (k: 'H' | 'V', p: Anchor['h']) => `<wp:position${k} relativeFrom="${p.from}">${p.align ? `<wp:align>${p.align}</wp:align>` : `<wp:posOffset>${Math.round((p.at ?? 0) * EMU)}</wp:posOffset>`}</wp:position${k}>`, d = (v: number) => Math.round(v * EMU);
      const wrap = a.wrap === 'none' ? '<wp:wrapNone/>' : a.wrap === 'lines' ? '<wp:wrapTopAndBottom/>' : a.shape ? `<wp:wrapTight wrapText="${a.text}"><wp:wrapPolygon>${a.shape.map(([x, y], i) => `<wp:${i ? 'lineTo' : 'start'} x="${Math.round(x * 21600)}" y="${Math.round(y * 21600)}"/>`).join('')}</wp:wrapPolygon></wp:wrapTight>` : `<wp:wrap${a.tight ? 'Tight' : 'Square'} wrapText="${a.text}"/>`;
      return `<w:drawing><wp:anchor distT="${d(a.top)}" distR="${d(a.right)}" distB="${d(a.bottom)}" distL="${d(a.left)}" behindDoc="${a.behind ? 1 : 0}"${a.z ? ` ppZ="${a.z}"` : ''}>${where('H', a.h)}${where('V', a.v)}${ext}${wrap}${pic}</wp:anchor></w:drawing>`;
    };

    /** One drawing as what stands for it; undefined: it stays as it is. */
    const convert = (raw: string, at: { cell: boolean; box: boolean }): { run: string; boxes: { n: number; xml: string }[]; order: number; behind: boolean } | undefined => {
      const found = drawn(raw, theme, types, (rel) => { const t = targets.get(rel); return t && zip.text(t.startsWith('/') ? t.slice(1) : `word/${t}`); }, (what) => out.lost.push(what), after, (rel) => !!picture(rel));
      if (!found) return undefined;
      const { items, w, h, anchor, alt } = found;
      out.missing.push(...found.missing); if (found.lone) out.lone += found.missing.length; out.stood += found.stood;
      if (!items.length && found.missing.length) return { run: '', boxes: [], order: found.order, behind: false };
      if (!items.length || !w && !h) return undefined;
      const one = items.length === 1 ? items[0] : undefined, texts = items.filter((i) => i.text), inPlace = at.cell || at.box;
      // A text box in a cell stays in its text, as the format has none there.
      if (one?.text && inPlace) { if (at.cell) out.inCells++; return undefined; }
      // A picture alone, which Word wrote the old way.
      if (one?.picture && !one.text && !one.pen && !/^wps:/.test(found.kind)) {
        if (!anchor && /^v:/.test(found.kind)) return undefined;
        return { run: drawing(one.picture, w, h, anchor, alt, one.crop, one.turn), boxes: [], order: found.order, behind: !!anchor?.behind };
      }
      const boxes: { n: number; xml: string }[] = [], bare = one?.text && isBox(one) && !one.flip[0] && !one.flip[1], room = anchor && anchor.wrap !== 'none' && !head;
      const seen = bare ? [] : items.filter((i) => i.fill || i.pen || i.picture || i.label);
      out.charts += found.charts; out.diagrams += found.diagrams;
      out.shapes += items.filter((i) => !found.of.has(i) && !i.text && !i.picture && (i.fill || i.pen)).length;
      out.unknown += items.filter((i) => !isKnown(i)).length;
      if (found.kind === 'v:textpath' || items.some((i) => i.warp)) out.arts++;
      const turned = one && (one.turn || one.text?.sideways), float = bare && room && !turned;
      let run = '';
      // What takes room in the text and is not a box of its own has it kept by a drawing, an empty one when nothing is seen.
      if (seen.length || (texts.length ? room && !float : !anchor || room)) {
        const d = draw(seen, w, h, picture), a = anchor && { ...anchor, h: anchor.h.align ? anchor.h : { ...anchor.h, at: (anchor.h.at ?? 0) + d.x }, v: anchor.v.align ? anchor.v : { ...anchor.v, at: (anchor.v.at ?? 0) + d.y }, ...(head && texts.length ? { wrap: 'none' as const } : {}) };
        run = drawing(put(d.svg), d.w, d.h, a && texts.length && a.wrap === 'none' ? { ...a, z: a.behind ? -2 : 0 } : a, alt);
      }
      for (const i of texts) {
        const t = i.text!, lw = bare && i.pen ? i.pen.width : 0, side = t.sideways ? [i.h, i.w] : [i.w, i.h], W = side[0] + lw, H = side[1] + lw, pad = t.inset.map((v) => Math.max(0, v - lw / 2));
        const css = [`width:${pt(Math.max(1, W - 2 * lw - pad[1] - pad[3]))}`, `${t.grows ? 'min-height' : 'height'}:${pt(Math.max(0, H - 2 * lw - pad[0] - pad[2]))}`, ...(t.grows ? [] : ['overflow:hidden']), ...(pad.some((v) => v) ? [`padding:${pad.map(pt).join(' ')}`] : []),
          ...(bare && i.pen ? [`border:${pt(lw)} ${i.pen.dash ? (i.pen.dash[0] <= 1 ? 'dotted' : 'dashed') : 'solid'} ${overWhite(i.pen.color, i.pen.opacity)}`] : []), ...(bare && i.fill ? [`background-color:${overWhite(i.fill.color, i.fill.opacity)}`] : []),
          ...(t.at === 'start' ? [] : [`align-content:${t.at}`]), ...(t.color ? [`color:${t.color}`] : []), ...((i.turn + (t.sideways ?? 0)) % 360 ? [`rotate:${+((i.turn + (t.sideways ?? 0)) % 360).toFixed(2)}deg`] : [])];
        const base: Anchor = anchor ?? { wrap: 'lines', tight: false, text: 'bothSides', h: { from: 'column', at: 0 }, v: { from: 'paragraph', at: 0 }, top: 0, right: 0, bottom: 0, left: 0, behind: false };
        const n = out.boxes.push({ anchor: base, w, h, css, placed: !float && !!(run || turned || (anchor && !room)), head, ...(!bare || lw || t.sideways ? { part: { x: i.x + (i.w - W) / 2, y: i.y + (i.h - H) / 2, w: W, h: H } } : {}), ...(anchor ? {} : { inline: true }), ...(t.link ? { link: t.link } : {}), z: base.behind ? -1 : run ? 1 : 0 }) - 1;
        boxes.push({ n, xml: scan(t.xml, { cell: false, box: true }) });
      }
      return { run, boxes, order: found.order, behind: !!anchor?.behind };
    };

    const scan = (x: string, at: { cell: boolean; box: boolean }): string => {
      const re = /<w:p(?=[ >])[^>]*?(\/?)>|<\/w:p>|<w:tc(?=[ >])[^>]*>|<\/w:tc>|<(mc:AlternateContent|w:drawing|w:pict|w:del|w:moveFrom|w:object)(?=[ >])[^>]*?(\/?)>/g;
      let done = 0, res = '', cells = 0, para = -1, gone = 0, loose = '';
      let waiting: { n: number; xml: string }[] = [], put: { boxes: { n: number }[]; order: number; behind: boolean; run: string }[] = [];
      for (let m; (m = re.exec(x)); ) {
        const t = m[0], obj = m[2];
        if (/^<w:tc/.test(t)) cells++; else if (t === '</w:tc>') cells--;
        else if (/^<w:p[ >]/.test(t)) { if (m[1]) continue; res += x.slice(done, m.index); done = m.index; para = res.length; waiting = []; put = []; }
        else if (t === '</w:p>') {
          // Words of a shape in a cell or in a box, where the format has no box: paragraphs after the one it hangs on.
          if (loose) { res += x.slice(done, m.index + t.length) + loose; done = m.index + t.length; loose = ''; para = -1; continue; }
          if (para < 0 || !put.length) { para = -1; continue; }
          res += x.slice(done, m.index + t.length); done = m.index + t.length;
          let p = res.slice(para);
          ranked(put, out.boxes, (from, to) => { p = p.replace(from, () => to); });
          if (waiting.length) {
            const ppr = p.match(/^<w:p[^>]*>\s*(<w:pPr>[\s\S]*?<\/w:pPr>)/)?.[1] ?? '', rest = p.slice(p.indexOf('>') + 1).replace(ppr, '');
            const empty = !/<w:t[ >]|<w:drawing|<w:pict|<w:tab\/>|<w:br\b|<w:object|<mc:Alt|<w:sym |<m:oMath|Reference\b|<w:fldChar|<w:bookmarkStart/.test(rest), alone = !head && !cells && empty && waiting.every((b) => { const o = out.boxes[b.n]; return o.inline; }) && !/<w:sectPr|<w:pageBreakBefore|<w:numPr/.test(ppr);
            const own = ppr.replace(/<w:sectPr[\s\S]*?<\/w:sectPr>|<w:numPr>[\s\S]*?<\/w:numPr>|<w:framePr [^>]*>|<w:pBdr>[\s\S]*?<\/w:pBdr>|<w:pageBreakBefore[^>]*>/g, '')
              // Its style may be of a list, and the sign of a box is no item of one.
              .replace(/<w:pPr>(\s*<w:pStyle [^>]*>)?/, (t) => `${t}<w:numPr><w:ilvl w:val="0"/><w:numId w:val="0"/></w:numPr>`);
            if (alone) for (const b of waiting) out.boxes[b.n].alone = true;
            const all = waiting.map((b) => `${BOX_MARK}<w:p>${own}<w:r><w:t>${BOX_OPEN}${b.n}</w:t></w:r></w:p>${b.xml}<w:p><w:r><w:t>${BOX_CLOSE}</w:t></w:r></w:p>${BOX_END}`).join('');
            p = all + (alone ? '' : p);
          }
          res = res.slice(0, para) + p;
          para = -1;
        } else if (obj && !m[3]) {
          const end = endOf(x, obj, m.index);
          if (/^w:(del|moveFrom|object)$/.test(obj) || gone) { re.lastIndex = end; continue; }
          const c = convert(x.slice(m.index, end), { cell: at.cell || cells > 0, box: at.box });
          re.lastIndex = end;
          if (!c) continue;
          res += x.slice(done, m.index) + c.run;
          done = end;
          if (cells || at.box) {
            if (c.boxes.length) { out.inCells += c.boxes.length; out.boxes.length = c.boxes[0].n; loose += c.boxes.map((b) => b.xml).join(''); }
            continue;
          }
          put.push(c);
          waiting.push(...c.boxes);
        }
      }
      return res + x.slice(done);
    };
    const next = scan(xml, { cell: false, box: false });
    if (next === xml) continue;
    // Word may name a namespace only where it is used.
    const root = next.match(/<w:(?:document|hdr|ftr)\b[^>]*>/)?.[0] ?? '', DML = 'http://schemas.openxmlformats.org/drawingml/2006';
    const missing = [['pic', 'picture'], ['a', 'main'], ['wp', 'wordprocessingDrawing']].filter(([p]) => !root.includes(` xmlns:${p}=`)).map(([p, u]) => ` xmlns:${p}="${DML}/${u}"`).join('');
    zip.set(name, next.replace(root, () => root.replace(/>$/, `${missing}>`)));
    if (more) zip.set(relsName, rels.replace(/<\/Relationships>|<Relationships([^>]*)\/>/, (t, a) => (t.startsWith('</') ? `${more}</Relationships>` : `<Relationships${a}>${more}</Relationships>`)));
  }
  linked(out);
  if (used) { const c = zip.text('[Content_Types].xml') ?? ''; if (!/Extension="svg"/i.test(c)) zip.set('[Content_Types].xml', c.replace(/<Types[^>]*>/, (t) => `${t}<Default Extension="svg" ContentType="image/svg+xml"/>`)); }
  return out;
}

/** Boxes Word fills one after another: a name in common (`--pagehtml-flow`). The text goes on in the order of the document, as it does in Word but for odd files. */
function linked(out: OnPage) {
  const runs = new Map<string, { b: TextBox; seq: number }[]>(), put = (k: string, b: TextBox, seq: number) => (runs.get(k) ?? runs.set(k, []).get(k)!).push({ b, seq });
  const named = new Map(out.boxes.flatMap((b) => (b.link && 'id' in b.link ? [[b.link.id, b] as const] : []))), nextOf = (b: TextBox) => (b.link && 'id' in b.link && b.link.next ? named.get(b.link.next) : undefined);
  for (const b of out.boxes) if (b.link && 'of' in b.link) put(`w${b.link.of}`, b, b.link.seq);
  const pointed = new Set([...named.values()].map(nextOf));
  for (const [id, b] of named) if (!pointed.has(b)) { let at: TextBox | undefined = b; for (let n = 0; at && n < 200; n++) { put(`v${id}`, at, n); at = nextOf(at); } }
  let n = 0;
  for (const all of runs.values()) {
    if (all.length < 2) continue;
    if (all.some((x, i) => i > 0 && x.seq <= all[i - 1].seq || out.boxes.indexOf(x.b) < out.boxes.indexOf(all[Math.max(0, i - 1)].b)) || all.some((x) => x.b.head)) { out.apart += all.length - 1; continue; }
    n++; out.runs += all.length;
    for (const { b } of all) { b.placed = true; delete b.alone; b.css = [...b.css.filter((c) => c !== 'overflow:hidden').map((c) => c.replace(/^min-height:/, 'height:')), `--pagehtml-flow:text${n}`]; }
  }
}

/** What Word draws over what, where it is not in the order of the text: things of one paragraph only. */
function ranked(put: { boxes: { n: number }[]; order: number; behind: boolean; run: string }[], boxes: TextBox[], swap: (from: string, to: string) => void) {
  for (const behind of [false, true]) {
    const all = put.filter((p) => p.behind === behind), by = [...all].sort((a, b) => a.order - b.order);
    if (all.length < 2 || all.every((p, i) => p === by[i]) && !all.some((p) => p.boxes.length && p.run)) continue;
    by.forEach((p, i) => {
      const z = behind ? 2 * (i - by.length) : 2 * i;
      for (const b of p.boxes) boxes[b.n].z = z + 1;
      if (p.run) swap(p.run, p.run.replace(/ ppZ="[^"]*"/, '').replace(/ behindDoc="\d"/, (t) => `${t} ppZ="${z}"`));
    });
  }
}

/** A drawing of any of Word's kinds: its shapes, its size and its place. */
function drawn(raw: string, theme: Paints, types: Map<string, X>, part: (rel: string) => string | undefined, lose: (what: string) => void, after: Set<string>, usable: (rel: string) => boolean, stands = false): { kind: string; items: Item[]; w: number; h: number; anchor?: Anchor; alt: string; order: number; charts: number; diagrams: number; /** What a chart or a diagram is drawn with. */ of: Set<Item>; missing: Others['missing']; stood: number; /** It is in no group. */ lone?: true } | undefined {
  const choice = raw.startsWith('<mc:') ? raw.match(/<mc:Choice[ >][\s\S]*<\/mc:Choice>/)?.[0] ?? raw : raw;
  const none = { charts: 0, diagrams: 0, of: new Set<Item>(), missing: [], stood: 0 };
  const root = treeOf(choice), d = deep(root, 'w:drawing'), alt = (s: string | undefined) => (s ?? '').replace(/["<>]/g, '');
  if (d) {
    const holder = kid(d, 'wp:anchor') ?? kid(d, 'wp:inline'), data = kid(kid(holder, 'a:graphic'), 'a:graphicData'), of = data?.kids.find((k) => /^(wps:wsp|wpg:wgp|wpc:wpc|c:chart|cx:chart|dgm:relIds|pic:pic)$/.test(k.name)), ext = kid(holder, 'wp:extent');
    if (!holder || !of || !ext) return undefined;
    const w = +ext.a.cx / EMU, h = +ext.a.cy / EMU, pr = kid(holder, 'wp:docPr');
    // A picture alone is the document's own (convert.ts), but for one that stands for something else.
    if (of.name === 'pic:pic' && !stands) return undefined;
    const drawnOf = new Set<Item>(), told: string[] = [], others: Others & { charts: number; diagrams: number } = { frame: (x, w2, h2) => { const c = deep(x, 'c:chart') ?? deep(x, 'dgm:relIds'); return c && other(c, w2, h2); }, missing: [], stood: 0, charts: 0, diagrams: 0 };
    /** A chart or a diagram, of its part in the file. */
    const other = (x: X, w: number, h: number): Item[] | undefined => {
      let items: Item[];
      if (x.name === 'c:chart') {
        const xml = part(x.a['r:id'] ?? ''), got = xml && chartItems(treeOf(xml), xml, w, h, theme, (what) => told.push(what));
        if (!got) return undefined;
        items = got; others.charts++;
      } else {
        const rel = part(x.a['r:dm'] ?? '')?.match(/<dsp:dataModelExt [^>]*relId="([^"]+)"/)?.[1], xml = rel && part(rel)?.replace(/(<\/?)dsp:sp(?=[ >])/g, '$1wps:wsp').replace(/(<\/?)dsp:(spPr|style|cNvPr)(?=[ />])/g, '$1wps:$2'), root2 = xml && treeOf(xml);
        if (!root2) return undefined;
        items = [...readDrawing(deep(root2, 'dsp:spTree') ?? root2, xml, w, h, theme), ...smartLabels(root2, xml, theme)]; others.diagrams++;
      }
      for (const i of items) drawnOf.add(i);
      return items;
    };
    const lone = /^(cx?:chart|dgm:relIds)$/.test(of.name), items = lone ? of.name === 'cx:chart' ? undefined : other(of, w, h) : of.name === 'pic:pic' ? readDrawing({ ...of, name: '', kids: [of] }, choice, w, h, theme).map((i) => ({ ...i, x: 0, y: 0, w, h })) : readDrawing(of, choice, w, h, theme, others);
    if (!items) others.missing.push(of.name === 'dgm:relIds' ? 'diagram' : 'chart');
    const anchor = holder.name === 'wp:anchor' ? readAnchor(choice.slice(holder.from, holder.to)) : undefined, order = +(holder.a.relativeHeight ?? 0);
    // Something of it is not drawn here: the picture Word saved for readers like this one, when all of that picture is there.
    if (others.missing.length && raw.startsWith('<mc:')) {
      const m = raw.match(/<mc:Fallback(?=[ >])[^>]*>([\s\S]*)<\/mc:Fallback>/), old = m && drawn(m[1], theme, types, part, () => {}, after, usable, true), pics = old?.items.filter((i) => i.picture) ?? [];
      if (old && pics.length && pics.every((i) => usable(i.picture!)) && !old.missing.length) return { ...old, kind: 'pic:pic', ...(anchor ? { anchor } : { anchor: undefined }), alt: alt(pr?.a.descr), order, stood: others.missing.length };
    }
    // One alone, with a picture of a kind that is not known here, stays as it is: the picture is told of with the others (inspect.ts).
    if (!items && /<pic:pic[ >]|<v:imagedata[ >]/.test(raw)) return undefined;
    if (!items) return { kind: of.name, items: [], w, h, alt: '', order, ...none, missing: others.missing, lone: true };
    told.forEach(lose);
    return { kind: of.name, items, w, h, ...(anchor ? { anchor } : {}), alt: alt(pr?.a.descr), order, charts: others.charts, diagrams: others.diagrams, of: drawnOf, missing: others.missing, stood: others.stood };
  }
  const p = raw.startsWith('<mc:') ? deep(treeOf(raw), 'w:pict') : deep(root, 'w:pict'), text = raw.startsWith('<mc:') ? raw : choice, v = p?.kids.find((k) => /^v:(shape|rect|roundrect|oval|line|group)$/.test(k.name));
  if (!v || v.a['o:hr'] === 't' || deep(p, 'o:OLEObject')) return undefined;
  const got = readVml(v, text, types, after), s = vmlStyle(v);
  if (!got) return undefined;
  const wrap = deep(v, 'w10:wrap'), num = (k: string) => vmlLength(s[k], 1);
  let anchor: Anchor | undefined;
  if (s.position === 'absolute' || v.name === 'v:line' && !s.position) {
    const from = (k: string, or: string) => ({ text: k === 'x' ? 'column' : 'paragraph', char: 'column', line: 'paragraph', margin: 'margin', page: 'page', 'left-margin-area': 'leftMargin', 'right-margin-area': 'rightMargin', 'top-margin-area': 'topMargin', 'bottom-margin-area': 'bottomMargin' } as Record<string, string>)[or] ?? (k === 'x' ? 'column' : 'paragraph');
    const where = (k: 'horizontal' | 'vertical', ax: 'x' | 'y', at: number | undefined) => { const al = s[`mso-position-${k}`]; return { from: from(ax, s[`mso-position-${k}-relative`] ?? wrap?.a[`anchor${ax}`] ?? 'text'), at: at ?? 0, ...(al && al !== 'absolute' ? { align: al } : {}) }; };
    const line = v.name === 'v:line' ? ['from', 'to'].map((k) => (v.a[k] ?? '0,0').split(',').map((q) => vmlLength(q, 1) ?? 0)) : undefined;
    const x = num('margin-left') ?? num('left') ?? 0, y = num('margin-top') ?? num('top') ?? 0, gap = (k: string, or: number) => num(`mso-wrap-distance-${k}`) ?? or, type = wrap?.a.type;
    anchor = {
      wrap: !type || type === 'none' ? 'none' : type === 'topAndBottom' ? 'lines' : 'square', tight: type === 'tight' || type === 'through', text: { left: 'left', right: 'right', largest: 'largest' }[wrap?.a.side ?? ''] ?? 'bothSides',
      h: where('horizontal', 'x', line ? x + Math.min(line[0][0], line[1][0]) : x), v: where('vertical', 'y', line ? y + Math.min(line[0][1], line[1][1]) : y), top: gap('top', 0), right: gap('right', 9), bottom: gap('bottom', 0), left: gap('left', 9), behind: +(s['z-index'] ?? 0) < 0,
    };
  }
  return { kind: got.items.some((i) => i.text) && deep(v, 'v:textpath')?.a.string ? 'v:textpath' : v.name, items: got.items, w: got.w, h: got.h, ...(anchor ? { anchor } : {}), alt: alt(v.a.alt), order: Math.abs(+(s['z-index'] ?? 0)), ...none };
}

const base64 = (b: Uint8Array) => { let s = ''; for (let i = 0; i < b.length; i += 0x8000) s += String.fromCharCode(...b.subarray(i, i + 0x8000)); return btoa(s); };
/** Our own drawings as text, not as the bytes mammoth writes. */
export const drawingsAsText = (html: string) => html.replace(/data:image\/svg\+xml;base64,([^"]+)/g, (_all, b: string) => svgUrl(new TextDecoder().decode(Uint8Array.from(atob(b), (c) => c.charCodeAt(0)))));
