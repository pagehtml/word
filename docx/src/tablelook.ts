// The styles of tables, both ways. From Word a table comes with its
// look on its cells, exactly as Word resolved it, and with the name of the style it is from,
// whose rules go into the stylesheet for the editor to put on others. To Word go the style and
// what of it the table shows, beside what the cells themselves have.
import { TABLE_PARTS, tableStyleCss, tableStyleLook, tableStylesOf, type StyleLook, type TablePart } from '../../document/src/tablestyles';
import { colorOf, esc, line } from './look';
import { cssColor } from './theme';
import { cssBorder } from './word';

const attr = (t: string | undefined, name: string) => t?.match(new RegExp(` w:${name}="([^"]*)"`))?.[1];
const tag = (xml: string, name: string) => xml.match(new RegExp(`<w:${name}(?: [^>]*)?/?>`))?.[0];
const block = (xml: string, name: string) => xml.match(new RegExp(`<w:${name}(?: [^>]*)?>[\\s\\S]*?</w:${name}>`))?.[0] ?? '';
const on = (t: string | undefined) => !!t && !/ w:val="(?:0|false|off)"/.test(t);

const WORD: Record<string, 'head' | TablePart> = { firstRow: 'head', lastRow: 'last-row', firstCol: 'first-col', lastCol: 'last-col', band1Horz: 'bands', band1Vert: 'col-bands' };

/** One line of a style, in CSS; undefined when it says nothing of it. */
function lineOf(xml: string, names: string[]): string | undefined {
  for (const n of names) {
    const t = tag(xml, n), val = attr(t, 'val');
    if (!t || !val) continue;
    if (val === 'nil' || val === 'none') return 'none';
    const { css, width } = cssBorder(val, Math.max(2, +(attr(t, 'sz') ?? 4)));
    return `${+width.toFixed(2)}pt ${css} ${cssColor(attr(t, 'color')) ?? '#000'}`;
  }
  return undefined;
}
const fillOf = (xml: string) => { const t = tag(block(xml, 'tcPr') || xml, 'shd'); return t && cssColor(attr(t, 'val') === 'solid' ? attr(t, 'color') : attr(t, 'fill')); };
function textOf(xml: string): Record<string, string> {
  const r = block(xml.replace(block(xml, 'pPr'), ''), 'rPr'), color = cssColor(attr(tag(r, 'color'), 'val')), out: Record<string, string> = {};
  if (tag(r, 'b')) out['font-weight'] = on(tag(r, 'b')) ? '700' : '400';
  if (tag(r, 'i')) out['font-style'] = on(tag(r, 'i')) ? 'italic' : 'normal';
  if (color) out.color = color;
  return out;
}
/** The sides a cell has of a border block, the inner lines of the part between its cells. */
function cellLines(xml: string, inner: boolean): Record<string, string> {
  const b = block(xml, inner ? 'tblBorders' : 'tcBorders'), out: Record<string, string> = {};
  if (inner) {
    for (const [css, n] of [['border-block', 'insideH'], ['border-inline', 'insideV']]) { const l = lineOf(b, [n]); if (l && l !== 'none') out[css] = l; }
    return out;
  }
  for (const [css, ...n] of [['border-top', 'top'], ['border-bottom', 'bottom'], ['border-inline-start', 'start', 'left'], ['border-inline-end', 'end', 'right']]) { const l = lineOf(b, n); if (l) out[css] = l; }
  return out;
}

const classFor = (name: string) => name.toLowerCase().replace(/[^\p{L}\p{N}]+/gu, '-').replace(/^-+|-+$/g, '').replace(/^(?=\d)/, 't-') || 'table-style';

/** The table styles of a Word file: the class each has here, and the rules of those that were asked for. */
export class WordTableStyles {
  private xml = new Map<string, string>();
  private names = new Map<string, string>();
  private used = new Map<string, string>();
  constructor(stylesXml: string | undefined, private free: (name: string) => string) {
    for (const m of (stylesXml ?? '').matchAll(/<w:style [^>]*w:type="table"[^>]*>[\s\S]*?<\/w:style>/g)) {
      const head = m[0].slice(0, m[0].indexOf('>') + 1), id = attr(head, 'styleId');
      // The default one says nothing of a look, and no table is told apart by it.
      if (id && !/ w:default="(?:1|true|on)"/.test(head)) { this.xml.set(id, m[0]); this.names.set(id, attr(tag(m[0], 'name'), 'val') ?? id); }
    }
  }
  /** What a table says of where its look is from: the class of its style, and the parts of it that show. */
  said(tblPr: string): string | undefined {
    const id = attr(tag(tblPr, 'tblStyle'), 'val');
    if (!id || !this.xml.has(id)) return undefined;
    let name = this.used.get(id);
    if (!name) this.used.set(id, name = this.free(classFor(this.names.get(id)!)));
    const l = tag(tblPr, 'tblLook'), bits = parseInt(attr(l, 'val') ?? '04A0', 16);
    const bit = (n: string, mask: number) => { const v = attr(l, n); return v === undefined ? !!(bits & mask) : !/^(?:0|false|off)$/.test(v); };
    const look = this.look(id), parts: string[] = [];
    if (!bit('noHBand', 0x200) && look.bands) parts.push('bands');
    if (!bit('noVBand', 0x400) && look['col-bands']) parts.push('col-bands');
    if (bit('firstColumn', 0x80)) parts.push('first-col');
    if (bit('lastColumn', 0x100)) parts.push('last-col');
    if (bit('lastRow', 0x40)) parts.push('last-row');
    return [name, ...(bit('firstRow', 0x20) ? ['head'] : []), ...parts].join(' ');
  }
  private look(id: string): StyleLook {
    const chain: string[] = [], seen = new Set<string>(), out: StyleLook = {};
    for (let at: string | undefined = id; at && !seen.has(at) && this.xml.has(at); at = attr(tag(this.xml.get(at)!, 'basedOn'), 'val')) { seen.add(at); chain.unshift(this.xml.get(at)!); }
    const add = (part: 'all' | 'head' | TablePart, cell: Record<string, string>, text: Record<string, string>) => {
      if (Object.keys(cell).length) (out[part] ??= {}).cell = { ...out[part]?.cell, ...cell };
      if (Object.keys(text).length) (out[part] ??= {}).text = { ...out[part]?.text, ...text };
    };
    for (const x of chain) {
      const whole = x.replace(/<w:tblStylePr [\s\S]*?<\/w:tblStylePr>/g, ''), b = block(whole, 'tblBorders'), fill = fillOf(whole);
      for (const [css, ...n] of [['border-top', 'top'], ['border-bottom', 'bottom'], ['border-inline-start', 'start', 'left'], ['border-inline-end', 'end', 'right']]) { const l = lineOf(b, n); if (l) (out.table ??= {})[css] = l; }
      add('all', { ...cellLines(whole, true), ...cellLines(whole, false), ...(fill ? { 'background-color': fill } : {}) }, textOf(whole));
      for (const m of x.matchAll(/<w:tblStylePr [^>]*w:type="(\w+)"[^>]*>([\s\S]*?)<\/w:tblStylePr>/g)) {
        const part = WORD[m[1]], f = part && fillOf(m[2]);
        if (part) add(part, { ...cellLines(m[2], false), ...(f ? { 'background-color': f } : {}) }, textOf(m[2]));
      }
    }
    return out;
  }
  /** The rules of the styles some table is from. */
  css(): string[] { return [...this.used].map(([id, name]) => tableStyleCss(name, this.names.get(id)!, this.look(id))); }
}

// ---- To Word ------------------------------------------------------------------------------

const SIDES: [string, string[]][] = [['top', ['border-top', 'border-block', 'border']], ['left', ['border-inline-start', 'border-inline', 'border']], ['bottom', ['border-bottom', 'border-block', 'border']], ['right', ['border-inline-end', 'border-inline', 'border']]];
/** One line of CSS, as Word has it. */
function wordLine(side: string, css: string | undefined, color?: string): string {
  if (!css) return '';
  if (/^(none|0(px|pt)?)(\s|$)/.test(css.trim())) return `<w:${side} w:val="nil"/>`;
  const m = /^\s*([\d.]+)(pt|px)\s+(\w+)\s+(.+?)\s*$/.exec(css);
  return m ? line(side, +m[1] * (m[2] === 'pt' ? 4 / 3 : 1), color ?? m[4], 0, m[3]) : '';
}

/** The table styles of the document, as `w:style` elements; `idOf` names each. `resolve`: a color of the theme with its value. */
export function tableStylesXml(css: readonly string[], idOf: (className: string) => string, resolve: (v: string) => string): string[] {
  return tableStylesOf(css).map(({ className, name }) => {
    const look = tableStyleLook(css, className), get = (d: Record<string, string> | undefined, keys: string[]) => { const v = keys.map((k) => d?.[k]).find((x) => x !== undefined); return v === undefined ? undefined : resolve(v); };
    const rPr = (t: Record<string, string> | undefined) => {
      if (!t) return '';
      const c = t.color && colorOf(resolve(t.color)), b = t['font-weight'], i = t['font-style'];
      const x = `${b ? (+b >= 600 || b === 'bold' ? '<w:b/><w:bCs/>' : '<w:b w:val="0"/><w:bCs w:val="0"/>') : ''}${i ? (i === 'italic' ? '<w:i/><w:iCs/>' : '<w:i w:val="0"/><w:iCs w:val="0"/>') : ''}${c ? `<w:color w:val="${c}"/>` : ''}`;
      return x && `<w:rPr>${x}</w:rPr>`;
    };
    const shd = (d: Record<string, string> | undefined) => { const c = d?.['background-color'] && colorOf(resolve(d['background-color'])); return c ? `<w:shd w:val="clear" w:color="auto" w:fill="${c}"/>` : ''; };
    const all = look.all?.cell, outer = SIDES.map(([side, k]) => wordLine(side, get(look.table, k) ?? get(all, k))).join('');
    const inner = wordLine('insideH', get(all, ['border-block', 'border-top', 'border'])) + wordLine('insideV', get(all, ['border-inline', 'border-inline-start', 'border']));
    const some = Object.entries(WORD).sort(([a], [b]) => (a < b ? -1 : 1)).flatMap(([type, part]) => {
      const l = look[part], color = l?.cell?.['border-color'];
      const lines = SIDES.map(([side, k]) => wordLine(side, get(l?.cell, k) ?? (color ? get(all, k) : undefined), color && resolve(color))).join('');
      const tcPr = `${lines && `<w:tcBorders>${lines}</w:tcBorders>`}${shd(l?.cell)}`, x = `${rPr(l?.text)}${tcPr && `<w:tcPr>${tcPr}</w:tcPr>`}`;
      return x ? [`<w:tblStylePr w:type="${type}">${x}</w:tblStylePr>`] : [];
    });
    const own = /^(Table Grid|(Grid|List) Table \d.*|Plain Table \d|Light .*|Medium .*|Dark .*|Colorful .*)$/i.test(name);
    return `<w:style w:type="table"${own ? '' : ' w:customStyle="1"'} w:styleId="${idOf(className)}"><w:name w:val="${esc(name)}"/>${rPr(look.all?.text)}<w:tblPr><w:tblStyleRowBandSize w:val="1"/><w:tblStyleColBandSize w:val="1"/>${outer || inner ? `<w:tblBorders>${outer}${inner}</w:tblBorders>` : ''}</w:tblPr>${shd(all) ? `<w:tcPr>${shd(all)}</w:tcPr>` : ''}${some.join('')}</w:style>`;
  });
}

/** Which parts of its style a table shows, as Word says it. */
export function tableLookXml(parts: readonly string[], head: boolean): string {
  const has = (p: (typeof TABLE_PARTS)[number]) => parts.includes(p), b = (x: boolean) => (x ? 1 : 0);
  const bits = (head ? 0x20 : 0) | (has('last-row') ? 0x40 : 0) | (has('first-col') ? 0x80 : 0) | (has('last-col') ? 0x100 : 0) | (has('bands') ? 0 : 0x200) | (has('col-bands') ? 0 : 0x400);
  return `<w:tblLook w:val="${bits.toString(16).toUpperCase().padStart(4, '0')}" w:firstRow="${b(head)}" w:lastRow="${b(has('last-row'))}" w:firstColumn="${b(has('first-col'))}" w:lastColumn="${b(has('last-col'))}" w:noHBand="${b(!has('bands'))}" w:noVBand="${b(!has('col-bands'))}"/>`;
}
