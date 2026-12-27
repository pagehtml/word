// Word's tables in the format ("טבלאות"): what mammoth drops
// of a table is read from the XML and written on its HTML as CSS. The direction, the width
// of the table and of its columns, where it stands, the padding, the borders, the shading,
// the vertical alignment and the height of a row.
//
// Word joins the borders of neighbouring cells into one; the format has separate borders
// only. So the spacing is 0 and each shared edge is drawn by one cell, the earlier one.
//
// Matched by order: tables, rows and cells of the XML against those mammoth wrote. A table
// whose rows or cells do not match gets its direction only, and the report says so.
import { blockIdOf } from '../../document/src/blockid';
import { say } from '../../document/src/words';
import { beside, readFrame, type Area, type Beside } from './beside';
import { besideNotices, type Notice } from './inspect';
import { columnOf, type Section } from './page';
import { cssColor } from './theme';
import { wasAttr, who, type Former } from './review';
import type { WordTableStyles } from './tablelook';
import { cssBorder } from './word';

// ---- The XML ------------------------------------------------------------------------------

/** `was`: the properties before a tracked change of them. */
interface XCell { pr: string; was?: Former; tables: XTable[] }
interface XRow { pr: string; was?: Former; cells: XCell[]; id?: string }
export interface XTable { pr: string; was?: Former; grid: number[]; gridWas?: number[]; rows: XRow[]; /** The number of its section, for one in the text itself. */ section?: number }

/** The tables of a part, each with its rows and cells and the tables in them, in preorder through `all`. */
export function readTables(xml: string): { all: XTable[] } {
  const all: XTable[] = [], sects = [...xml.matchAll(/<\/w:sectPr>/g)].map((m) => m.index!);
  let ends = 0;
  const stack: { table: XTable; row?: XRow; cell?: XCell }[] = [];
  // Properties are read whole, so what they hold (w:tblPrChange with an old w:tblPr, say) is not taken for structure.
  const TOKEN = /<w:tbl>|<\/w:tbl>|<w:tr(?: [^>]*)?>|<\/w:tr>|<w:tc>|<\/w:tc>|<w:(tblPr|tblGrid|trPr|tcPr)>(?:<w:(?:\1)Change[ >][\s\S]*?<\/w:(?:\1)Change>|[\s\S])*?<\/w:\1>|<w:tblPrEx>[\s\S]*?<\/w:tblPrEx>/g;
  for (const m of xml.matchAll(TOKEN)) {
    const top = stack[stack.length - 1];
    const t = m[0];
    if (t === '<w:tbl>') {
      while (ends < sects.length && sects[ends] < m.index!) ends++;
      const table: XTable = { pr: '', grid: [], rows: [], ...(stack.length ? {} : { section: ends }) };
      all.push(table);
      top?.cell?.tables.push(table);
      stack.push({ table });
    } else if (!top) continue;
    else if (t === '</w:tbl>') stack.pop();
    else if (/^<w:tr[ >]/.test(t)) top.table.rows.push((top.row = { pr: '', cells: [], id: / w14:paraId="([^"]*)"/.exec(t)?.[1] }));
    else if (t === '<w:tc>') top.row?.cells.push((top.cell = { pr: '', tables: [] }));
    else if (t === '</w:tc>') top.cell = undefined;
    else if (t === '</w:tr>') top.row = undefined;
    else if (m[1] === 'tblPr') { top.table.pr = withoutChange(t); const was = changed(t, 'tblPr'); if (was) top.table.was = was; }
    else if (m[1] === 'tblGrid') {
      const cols = (x: string) => [...x.matchAll(/<w:gridCol(?: [^>]*?w:w="(\d+)")?[^>]*>/g)].map((g) => +(g[1] ?? 0)), was = t.match(/<w:tblGridChange [\s\S]*?<\/w:tblGridChange>/)?.[0];
      top.table.grid = cols(withoutChange(t));
      // It has no name in it, and Word does not show it: it goes with a change of the table that has.
      if (was) top.table.gridWas = cols(was);
    }
    else if (m[1] === 'trPr' && top.row) { top.row.pr = withoutChange(t); const was = changed(t, 'trPr'); if (was) top.row.was = was; }
    else if (m[1] === 'tcPr' && top.cell) { top.cell.pr = withoutChange(t); const was = changed(t, 'tcPr'); if (was) top.cell.was = was; }
  }
  return { all };
}
const withoutChange = (xml: string) => xml.replace(/<w:(tblPrChange|trPrChange|tcPrChange|tblGridChange)[ >][\s\S]*?<\/w:\1>/g, '');
/** What the properties say of a change of the look: who, and what they were. */
const changed = (xml: string, of: 'tblPr' | 'trPr' | 'tcPr'): Former | undefined => {
  const m = xml.match(new RegExp(`(<w:${of}Change [^>]*>)([\\s\\S]*?)</w:${of}Change>`));
  return m ? { ...who(m[1]), props: m[2] } : undefined;
};
/** A row or a cell that was put in or taken out, as its element says it. */
const markAttr = (xml: string, ins: string, del: string): string => {
  const m = withoutChange(xml).match(new RegExp(`<w:(${ins}|${del}) [^>]*>`));
  if (!m) return '';
  const w = who(m[0]);
  return ` data-pagehtml-change="${m[1] === ins ? 'ins' : 'del'}"${w.author ? ` data-pagehtml-change-author="${attrText(w.author)}"` : ''}${w.time ? ` data-pagehtml-change-time="${attrText(w.time)}"` : ''}`;
};
const attrText = (t: string) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');
/** The table as it was before the changes of its look. Nothing: there are none. */
function formerTable(t: XTable): XTable | undefined {
  if (!t.was && !t.rows.some((r) => r.was || r.cells.some((c) => c.was))) return undefined;
  // What cells stand where is not of the look.
  const grid = /<w:(?:gridSpan|vMerge|hMerge)(?: [^>]*)?\/?>/g;
  return { ...t, pr: t.was?.props ?? t.pr, grid: t.gridWas ?? t.grid, rows: t.rows.map((r) => ({ ...r, pr: r.was?.props ?? r.pr, cells: r.cells.map((c) => ({ ...c, pr: c.was ? c.was.props.replace(grid, '') + (c.pr.match(grid) ?? []).join('') : c.pr })) })) };
}
const declared = (css: string) => new Map(css.split(';').flatMap((d) => { const i = d.indexOf(':'); return i > 0 ? [[d.slice(0, i).trim(), d.slice(i + 1).trim()] as const] : []; }));
/** What was, where it is otherwise now, as an element says it. */
function toldWas(f: Former, was: string, now: string, dir?: string): string {
  const a = declared(was), b = declared(now), out = [...new Set([...a.keys(), ...b.keys()])].flatMap((p) => (a.get(p) === b.get(p) ? [] : [`${p}: ${a.get(p) ?? 'unset'}`]));
  return out.length || dir !== undefined ? wasAttr(f, out.join('; '), { dir }) : '';
}

const attr = (tag: string | undefined, name: string) => tag?.match(new RegExp(` w:${name}="([^"]*)"`))?.[1];
const tag = (xml: string, name: string) => xml.match(new RegExp(`<w:${name}(?: [^>]*)?/?>`))?.[0];
const block = (xml: string, name: string) => xml.match(new RegExp(`<w:${name}>([\\s\\S]*?)</w:${name}>`))?.[1] ?? '';
const on = (xml: string, name: string) => { const t = tag(xml, name); return !!t && !['0', 'false', 'off'].includes(attr(t, 'val') ?? ''); };

// ---- The table's styles -------------------------------------------------------------------

/** What the table styles say, from the style the table names (or the default) down to what it is based on. */
export class TableStyles {
  private styles = new Map<string, string>();
  private byDefault?: string;
  /** `fromText`: a file of the older Word, whose indent of a table is up to the text in its first cell and not up to its line. */
  constructor(xml: string | undefined, readonly fromText = false) {
    for (const m of (xml ?? '').matchAll(/<w:style [^>]*w:type="table"[^>]*>[\s\S]*?<\/w:style>/g)) {
      const head = m[0].slice(0, m[0].indexOf('>') + 1), id = attr(head, 'styleId');
      if (!id) continue;
      this.styles.set(id, m[0]);
      if (/^(1|true|on)$/.test(attr(head, 'default') ?? '')) this.byDefault = id;
    }
  }
  /** The properties of the whole table, the nearest first. What a style says of some rows or columns is written into them before (cells.ts). */
  chain(id: string | undefined): { props: string[] } {
    const props: string[] = [], seen = new Set<string>();
    for (let at = id && this.styles.has(id) ? id : this.byDefault; at && !seen.has(at);) {
      seen.add(at);
      const xml: string = this.styles.get(at) ?? '';
      props.push(xml.replace(/<w:tblStylePr [\s\S]*?<\/w:tblStylePr>/g, ''));
      at = attr(tag(xml, 'basedOn'), 'val');
    }
    return { props };
  }
}

// ---- Borders ------------------------------------------------------------------------------

type Side = 'top' | 'bottom' | 'start' | 'end';
const SIDES: Side[] = ['top', 'bottom', 'start', 'end'];
/** Word's left and right are a table's start and end, as an indent's are (word.ts). */
const NAMES: Record<string, string[]> = { top: ['top'], bottom: ['bottom'], start: ['start', 'left'], end: ['end', 'right'], insideH: ['insideH'], insideV: ['insideV'] };

/** A border's width in eighths of a point and its color; 'none' when Word says there is none; undefined when it says nothing. */
export type Border = { size: number; color: string; style?: string } | 'none' | undefined;

function border(xml: string, side: string, odd: { styles: number }): Border {
  for (const name of NAMES[side]) {
    const t = tag(xml, name), val = attr(t, 'val');
    if (!t || !val) continue;
    if (val === 'nil' || val === 'none') return 'none';
    const color = attr(t, 'color'), { css, width, as } = cssBorder(val, Math.max(2, +(attr(t, 'sz') ?? 4)));
    if (!as) odd.styles++;
    return { size: width * 8, ...(css === 'solid' ? {} : { style: css }), color: cssColor(color) ?? '#000' };
  }
  return undefined;
}
const real = (b: Border): b is { size: number; color: string; style?: string } => typeof b === 'object';
const same = (a: Border, b: Border) => (real(a) && real(b) ? a.size === b.size && a.color === b.color && a.style === b.style : real(a) === real(b));

/** A shared edge: what a cell sets itself wins over the table's, and a wider border over a narrower one (ECMA-376, §17.4.66). */
export function joined(a: { own: Border; table: Border }, b: { own: Border; table: Border }): Border {
  const own = [a.own, b.own].filter(real);
  if (own.length) return own.length === 2 && own[1].size > own[0].size ? own[1] : own[0];
  // With no border on one side, the other's is shown.
  const rest = [a, b].filter((x) => x.own === undefined).map((x) => x.table).filter(real);
  return rest[0] ?? 'none';
}

// ---- To CSS -------------------------------------------------------------------------------

/** The columns of a table in Word, at most. A number past it is no table's, and a list that long is no computer's. */
const MOST_COLS = 63;
interface GridCell { x: XCell; row: number; col: number; rows: number; cols: number }

/** The cells as mammoth writes them: a cell that goes on from the one above (w:vMerge) lengthens it. */
function gridCells(t: XTable): { cells: GridCell[]; perRow: GridCell[][]; cols: number } {
  const above = new Map<number, GridCell>();
  const cells: GridCell[] = [], perRow: GridCell[][] = [];
  let cols = 0;
  t.rows.forEach((r, row) => {
    let col = 0;
    const list: GridCell[] = [];
    for (const x of r.cells) {
      const span = Math.min(MOST_COLS, Math.max(1, +(attr(tag(x.pr, 'gridSpan'), 'val') ?? 1)));
      const merge = tag(x.pr, 'vMerge');
      const over = above.get(col);
      if (merge && attr(merge, 'val') !== 'restart' && over) over.rows++;
      else {
        const cell = { x, row, col, rows: 1, cols: span };
        above.set(col, cell);
        cells.push(cell);
        list.push(cell);
      }
      col += span;
    }
    cols = Math.max(cols, col);
    perRow.push(list);
  });
  return { cells, perRow, cols };
}

const pt = (n: number) => `${+n.toFixed(2)}pt`;
const twips = (n: number) => pt(n / 20);

export interface TableCounts { widths: number; borders: number; shaded: number; oddBorders: number; mixedEdges: number; floating: number; heights: number; placed: Beside[] }

/** The CSS of a table, its columns, rows and cells. */
export function tableCss(t: XTable, styles: TableStyles, counts: TableCounts, column?: Omit<Area, 'indentLeft' | 'indentRight'>) {
  const { cells, perRow, cols } = gridCells(t);
  const chain = styles.chain(attr(tag(t.pr, 'tblStyle'), 'val'));
  const layers = [t.pr, ...chain.props];
  const css: string[] = [];

  // The width. A fixed table, or one whose cells have a width, is as wide as Word made it
  // and no wider than its place, or than its share of it where Word lets it out into the margins; the columns keep their shares. A table sized by its
  // content in Word is sized by it here too. One that is not fixed is as wide as the columns Word saved, when what is in them asks for more than it was told.
  const layout = attr(tag(t.pr, 'tblLayout'), 'type');
  const tblW = tag(t.pr, 'tblW'), wType = attr(tblW, 'type'), w = parseFloat(attr(tblW, 'w') ?? '0');
  const sized = layout === 'fixed' || ((wType === 'dxa' || wType === 'pct') && w > 0) || cells.some((c) => /^(dxa|pct)$/.test(attr(tag(c.x.pr, 'tcW'), 'type') ?? '') && parseFloat(attr(tag(c.x.pr, 'tcW'), 'w') ?? '0') > 0);
  const grid = t.grid.slice(0, cols), total = grid.reduce((s, x) => s + x, 0);
  const pctWide = wType === 'pct' && w > 0, asWide = wType === 'dxa' && w > 0 ? (layout === 'fixed' || total < w + 40 ? w : total) : total;
  const colgroup = sized && cols > 0 && grid.length === cols && grid.every((x) => x > 0);
  if (colgroup) {
    const pct = wType === 'pct' && w > 0 ? ((attr(tblW, 'w') ?? '').endsWith('%') ? w : w / 50) : 0;
    css.push('table-layout:fixed', pct ? `width:${+Math.min(100, pct).toFixed(2)}%` : `width:min(${twips(asWide)},100%)`);
    counts.widths++;
  }

  // The spacing: Word writes half of it. With one, each cell has all its borders to itself.
  const spacing = +(attr(tag(t.pr, 'tblCellSpacing'), 'w') ?? 0) * 2;
  css.push(`border-spacing:${spacing ? twips(spacing) : 0}`);

  // Padding: the cell's, over the table's, over its styles'. A file that says nothing of it has none in Word, whatever ECMA-376 (17.4.42) says of 115 twips.
  const margin = (xml: string, side: Side) => { for (const n of NAMES[side]) { const v = attr(tag(xml, n), 'w'); if (v !== undefined) return +v; } return undefined; };
  const tableMargin = (side: Side) => { for (const l of layers) { const v = margin(block(l, 'tblCellMar'), side); if (v !== undefined) return v; } return 0; };

  // Where it stands, as Word places it ("איפה הטבלה עומדת").
  const jc = attr(tag(t.pr, 'jc'), 'val'), rtl = on(t.pr, 'bidiVisual'), C = column?.width ?? Infinity;
  // An older Word lets the padding of the first cell out: the text of a table is at the edge of the column, and not its line.
  // Of one that is told no indent at all, not by its style either, it is the table's padding and not the cell's.
  const said = layers.map((l) => tag(l, 'tblInd')).find((x) => x), pad = styles.fromText ? ((said || tag(t.pr, 'tblpPr') ? margin(block(cells[0]?.x.pr ?? '', 'tcMar'), 'start') : undefined) ?? tableMargin('start')) / 20 : 0, share = !colgroup || !pctWide ? 0 : ((attr(tblW, 'w') ?? '').endsWith('%') ? w : w / 50) / 100;
  const W = share ? share * (C + (styles.fromText ? (tableMargin('start') + tableMargin('end')) / 20 : 0)) : asWide / 20;
  const float = tag(t.pr, 'tblpPr'), read = float && colgroup && column && t.section !== undefined ? readFrame(float) : undefined;
  const at0 = read && !read.h.align && !rtl ? { ...read, h: { ...read.h, at: (read.h.at ?? 0) - pad } } : read;
  // Beside the text, when Word places it by itself and an inch is left at its side.
  const place = at0 && beside(at0, Math.min(C, W), { ...column!, indentLeft: 0, indentRight: 0 });
  if (float && !place) counts.floating++;
  if (place && !place.lines) { css.push(place.css); counts.placed.push(place); }
  else {
    const ind = (attr(said, 'type') ?? 'dxa') === 'dxa' ? +(attr(said, 'w') ?? 0) / 20 : 0;
    const end = jc === 'right' || jc === 'end', known = colgroup && Number.isFinite(C) && t.section !== undefined;
    // From the side its rows begin at. A floating one is measured from the left, whichever way its rows run.
    let from: number, middle = jc === 'center';
    if (at0) {
      const h = at0.h, far = h.align === 'right' || h.align === 'outside', x = h.align === 'center' ? (C - W) / 2 : far ? C - W + pad : h.align ? 0 : (h.at ?? 0) - (h.from === 'page' ? column!.left : 0);
      middle = h.align === 'center';
      from = rtl ? C - W - x : x;
    } else from = middle ? (C - W) / 2 : end ? C - W + pad : ind - pad;
    // In a section from right to left, from Word 2013 on, one whose place is not measured from the left does not go out at the left.
    if (known && !at0 && column!.rtl && !styles.fromText && (rtl || middle || end)) { const x = rtl ? C - W - from : from; if (x < -0.05) { from = rtl ? C - W : 0; middle = false; } }
    // Wherever it goes, all of it is on the sheet: one that is not stays in the column, where all of it is read. In columns side by side it would lie on the next.
    const c = column!, [before, after] = rtl ? [c?.right, c?.left] : [c?.left, c?.right], out = from < -0.05 || from + W > C + 0.05;
    const fits = known && (!out || (pad && from >= -pad - 2 && from + W <= C + pad + 2) || (Math.abs(c.left + C + c.right - c.page) < 1 && from >= -before - 0.05 && from + W <= C + after + 0.05));
    // Wider by less than half a point is Word's own rounding.
    const near = Math.abs(from) < 0.5 && W < C + 0.5, last = (end && !at0) || (!!at0 && !rtl && /^(right|outside)$/.test(at0.h.align ?? ''));
    if (fits && share && !near) css[1] = `width:${+((W / C) * 100).toFixed(2)}%`;
    if (fits && near) css.push(middle ? 'margin-inline:auto' : last ? 'margin-inline-start:auto' : 'margin-inline-end:auto');
    else if (fits) {
      if (out && !share) css[1] = `width:min(${pt(W)},${Math.ceil((W / C) * 10000 - 1e-6) / 100}%)`;
      css.push(middle ? (out ? `margin-inline:${pt(from)}` : 'margin-inline:auto') : last && !out ? 'margin-inline-start:auto' : `margin-inline-start:${pt(from)};margin-inline-end:auto`);
    } else css.push(middle ? 'margin-inline:auto' : last ? 'margin-inline-start:auto' : !share && !known && (from > 0.05 || (from < -0.05 && from >= -pad - 2)) ? `margin-inline-start:${pt(from)};margin-inline-end:auto` : 'margin-inline-end:auto');
  }

  // Borders: every edge between two cells once, in a grid of edges.
  const odd = { styles: 0 };
  const tableBorder = (side: string): Border => {
    for (const l of layers) { const b = border(block(l, 'tblBorders'), side, odd); if (b !== undefined) return b; }
    return undefined;
  };
  const outer = { top: tableBorder('top'), bottom: tableBorder('bottom'), start: tableBorder('start'), end: tableBorder('end') };
  const inH = tableBorder('insideH'), inV = tableBorder('insideV');
  const own = new Map(cells.map((c) => { const xml = block(c.x.pr, 'tcBorders'); return [c, Object.fromEntries(SIDES.map((s) => [s, border(xml, s, odd)])) as Record<Side, Border>]; }));
  counts.oddBorders += odd.styles;
  const at: GridCell[][] = t.rows.map(() => []);
  for (const c of cells) for (let r = c.row; r < c.row + c.rows; r++) for (let k = c.col; k < c.col + c.cols; k++) at[r][k] = c;
  const drawn = new Map(cells.map((c) => [c, {} as Partial<Record<Side, Border>>]));
  const facing: Record<Side, Side> = { top: 'bottom', bottom: 'top', start: 'end', end: 'start' };
  /** A side of a cell, column by column or row by row: the cell across it, and the border there. */
  const edge = (c: GridCell, side: Side): { over?: GridCell; b: Border }[] => {
    const across = side === 'top' || side === 'bottom', o = own.get(c)![side];
    return Array.from({ length: across ? c.cols : c.rows }, (_, k) => {
      const over = across ? at[side === 'top' ? c.row - 1 : c.row + c.rows]?.[c.col + k] : at[c.row + k][side === 'start' ? c.col - 1 : c.col + c.cols];
      const table = over ? (across ? inH : inV) : outer[side];
      return { over, b: spacing || !over ? o ?? table : joined({ own: o, table }, { own: own.get(over)![facing[side]], table }) };
    });
  };
  const draw = (c: GridCell, side: Side, parts: { b: Border }[]) => {
    if (!parts.every((p) => same(p.b, parts[0].b))) counts.mixedEdges++;
    const b = parts.map((p) => p.b).filter(real).sort((x, y) => y.size - x.size)[0];
    if (b) drawn.get(c)![side] = b;
  };
  // The earlier cell of a pair draws the edge between them; one whose side has different
  // borders along it leaves them to the cells across it.
  const leaves = new Set<string>();
  const key = (c: GridCell, side: Side) => `${c.row}|${c.col}|${side}`;
  for (const c of cells) for (const side of ['bottom', 'end'] as const) {
    const parts = edge(c, side);
    if (!spacing && parts.every((p) => p.over) && !parts.every((p) => same(p.b, parts[0].b))) leaves.add(key(c, side));
    else draw(c, side, parts);
  }
  for (const c of cells) for (const side of ['top', 'start'] as const) {
    const mine = edge(c, side).filter((p) => spacing || !p.over || leaves.has(key(p.over, facing[side])));
    if (mine.length) draw(c, side, mine);
  }
  if ([...drawn.values()].some((d) => SIDES.some((s) => real(d[s])))) counts.borders++;

  const whole = { top: tableMargin('top'), bottom: tableMargin('bottom'), start: tableMargin('start'), end: tableMargin('end') };

  const styleFill = chain.props.map((p) => fill(block(p, 'tcPr'))).find((x) => x) ?? chain.props.map((p) => fill(block(p, 'tblPr'))).find((x) => x);
  const cellCss = (c: GridCell): string => {
    const out: string[] = [];
    const mar = block(c.x.pr, 'tcMar');
    const [pt1, pb, ps, pe] = (['top', 'bottom', 'start', 'end'] as Side[]).map((s) => margin(mar, s) ?? whole[s as Side]);
    const z = (n: number) => (n ? twips(n) : '0');
    if (ps === pe) out.push(pt1 === pb ? `padding:${z(pt1)} ${z(ps)}` : `padding:${z(pt1)} ${z(ps)} ${z(pb)}`);
    else out.push(`padding-block:${z(pt1)} ${z(pb)}`, `padding-inline:${z(ps)} ${z(pe)}`);
    const d = drawn.get(c)!, line = (b: Border) => (real(b) ? `${pt(b.size / 8)} ${b.style ?? 'solid'} ${b.color}` : '');
    if (real(d.top) && SIDES.every((s) => real(d[s]) && same(d[s], d.top))) out.push(`border:${line(d.top)}`);
    else for (const s of SIDES) if (real(d[s])) out.push(`border-${s === 'top' || s === 'bottom' ? s : `inline-${s}`}:${line(d[s])}`);
    const shd = tag(c.x.pr, 'shd');
    const color = shd ? fill(c.x.pr) : styleFill ?? fill(t.pr);
    if (color) { out.push(`background-color:${color}`); counts.shaded++; }
    const v = attr(tag(c.x.pr, 'vAlign'), 'val') ?? chain.props.map((p) => attr(tag(block(p, 'tcPr'), 'vAlign'), 'val')).find((x) => x);
    const way = attr(tag(c.x.pr, 'textDirection'), 'val');
    if (way === 'btLr') out.push('writing-mode:sideways-lr'); else if (/^(tbRl|tbRlV|tbLrV)$/.test(way ?? '')) out.push('writing-mode:vertical-rl');
    if (v === 'center' || v === 'bottom') out.push(`vertical-align:${v === 'center' ? 'middle' : 'bottom'}`);
    return out.join(';');
  };

  return {
    dir: on(t.pr, 'bidiVisual') ? ('rtl' as const) : undefined,
    css: css.join(';'),
    cols: colgroup ? grid.map((x) => `${+((x / total) * 100).toFixed(3)}%`) : null,
    rows: t.rows.map((r, i) => {
      // A cell across rows shares a written height out differently in each browser: the format has none there.
      const across = cells.some((c) => c.rows > 1 && i >= c.row && i < c.row + c.rows);
      const asked = +(attr(tag(r.pr, 'trHeight'), 'val') ?? 0), h = across ? 0 : asked;
      if (across && asked > 0) counts.heights++;
      // A cell's content stands at its top in Word, in its middle in a browser.
      return { id: blockIdOf(r.id), css: `vertical-align:top${on(r.pr, 'cantSplit') || on(r.pr, 'tblHeader') ? '' : ';break-inside:auto'}${h > 0 ? `;height:${twips(h)}` : ''}`, cells: perRow[i].map(cellCss) };
    }),
  };
}

/** The shading of a cell: its fill, or its pattern's color when that covers it. */
function fill(pr: string): string | undefined {
  const t = tag(pr, 'shd');
  const c = attr(t, 'val') === 'solid' ? attr(t, 'color') : attr(t, 'fill');
  return cssColor(c);
}

// ---- On the HTML --------------------------------------------------------------------------

export function restoreTables(html: string, doc: string, stylesXml?: string, sections: Section[] = [], named?: WordTableStyles, older = false): { html: string; notices: Notice[] } {
  const { all } = readTables(doc);
  const at = html.search(/<li id="(?:footnote|endnote)-/);
  const end = at < 0 ? html.length : html.lastIndexOf('<ol', at);
  const body = html.slice(0, end);
  const found = (body.match(/<table[ >]/g) ?? []).length;
  if (!all.length) return { html, notices: [] };
  if (found !== all.length) return { html, notices: [{ level: 'changed', text: say('import.tables-unmatched', { found }) }] };

  const counts: TableCounts = { widths: 0, borders: 0, shaded: 0, oddBorders: 0, mixedEdges: 0, floating: 0, heights: 0, placed: [] };
  const styles = new TableStyles(stylesXml, older);
  // How many cells mammoth wrote in each row of each table.
  const shape: number[][] = [], open: number[][] = [];
  for (const m of body.matchAll(/<(table|tr|td|th)[ >]|<\/table>/g)) {
    if (m[1] === 'table') { const rows: number[] = []; shape.push(rows); open.push(rows); }
    else if (!m[1]) open.pop();
    else if (m[1] === 'tr') open[open.length - 1]?.push(0);
    else { const rows = open[open.length - 1]; if (rows?.length) rows[rows.length - 1]++; }
  }
  let unmatched = 0, rtl = 0, next = 0;
  const sectOf = (t: XTable) => (t.section === undefined ? undefined : columnOf(sections[Math.min(t.section, sections.length - 1)]));
  const plans = all.map((t, i) => {
    const own = { ...counts, placed: [...counts.placed] }, p = tableCss(t, styles, own, sectOf(t)), before = formerTable(t);
    if (p.rows.length !== shape[i].length || p.rows.some((r, k) => r.cells.length !== shape[i][k])) { unmatched++; return { x: t, dir: p.dir, css: '', cols: null, rows: [] }; }
    Object.assign(counts, own);
    return { ...p, x: t, said: named?.said(t.pr), ...(before ? { was: tableCss(before, styles, { ...counts, placed: [] }, sectOf(t)) } : {}) };
  });
  const stack: { plan: (typeof plans)[number]; row: number; cell: number }[] = [];
  // The styles written here come before a style mammoth's cell already has (the alignment of its paragraph).
  const add = (attrs: string, css: string) => (!css ? attrs : / style="/.test(attrs) ? attrs.replace(/ style="/, ` style="${css};`) : `${attrs} style="${css}"`);
  const out = body.replace(/<(table|tr|td|th)((?: [^>]*)?)>|<\/table>/g, (whole, name: string | undefined, attrs: string = '') => {
    if (!name) { stack.pop(); return whole; }
    if (name === 'table') {
      const plan = plans[next++];
      stack.push({ plan, row: -1, cell: -1 });
      if (plan.dir) rtl++;
      const w = 'was' in plan ? plan.was : undefined, by = plan.x.was ?? plan.x.rows.flatMap((r) => [r.was, ...r.cells.map((c) => c.was)]).find(Boolean);
      const told = w && by ? toldWas(by, w.css, plan.css, w.dir === plan.dir ? undefined : w.dir ? 'rtl' : 'ltr') : '', cols = w && by && plan.cols && w.cols ? plan.cols.map((x, k) => (w.cols![k] === undefined || w.cols![k] === x ? '' : wasAttr(by, `width: ${w.cols![k]}`))) : [];
      return `<table${told}${plan.dir ? ' dir="rtl"' : ''}${'said' in plan && plan.said ? ` data-pagehtml-table-style="${plan.said}"` : ''}${add(attrs, plan.css)}>${plan.cols ? `<colgroup>${plan.cols.map((w, k) => `<col style="width:${w}"${cols[k] ?? ''}>`).join('')}</colgroup>` : ''}`;
    }
    const top = stack[stack.length - 1];
    if (!top) return whole;
    if (name === 'tr') { top.row++; top.cell = -1; const r = top.plan.rows[top.row], x = top.plan.x.rows[top.row], w = 'was' in top.plan ? top.plan.was?.rows[top.row] : undefined; return `<tr${x ? markAttr(x.pr, 'rowins', 'rowdel') : ''}${w && x?.was ? toldWas(x.was, w.css, r?.css ?? '') : ''}${r?.id ? ` data-pagehtml-block="${r.id}"` : ''}${add(attrs, r?.css ?? '')}>`; }
    top.cell++;
    // Word does not set a header row apart by itself; a browser makes a th bold and centered.
    const css = top.plan.rows[top.row]?.cells[top.cell] ?? '';
    const cell = top.plan.x.rows[top.row]?.cells[top.cell], w = 'was' in top.plan ? top.plan.was?.rows[top.row]?.cells[top.cell] : undefined, by = cell?.was ?? top.plan.x.was;
    return `<${name}${cell ? markAttr(cell.pr, 'cellIns', 'cellDel') : ''}${w !== undefined && by ? toldWas(by, w, css) : ''}${add(attrs, name === 'th' ? `font-weight:normal;text-align:start${css ? ';' + css : ''}` : css)}>`;
  });
  const notices: Notice[] = [];
  const kept = [counts.widths && say('import.kept-widths'), counts.borders && say('import.kept-borders'), counts.shaded && say('import.kept-colors'), say('import.kept-padding')].filter(Boolean).join(', ');
  if (all.length > unmatched) notices.push({ level: 'ok', text: (rtl ? say('import.tables-rtl', { count: all.length - unmatched, kept, rtl }) : say('import.tables', { count: all.length - unmatched, kept })) });
  if (unmatched) notices.push({ level: 'changed', text: say('import.tables-plain', { count: unmatched }) });
  if (counts.oddBorders) notices.push({ level: 'changed', text: say('import.table-dashes') });
  if (counts.mixedEdges) notices.push({ level: 'changed', text: say('import.table-merged-edges', { count: counts.mixedEdges }) });
  if (counts.heights) notices.push({ level: 'changed', text: say('import.table-heights', { count: counts.heights }) });
  if (counts.placed.length) notices.push({ level: 'ok', text: say('import.tables-beside', { count: counts.placed.length }) }, ...besideNotices(counts.placed));
  if (counts.floating) notices.push({ level: 'changed', text: say('import.tables-floating', { count: counts.floating }) });
  return { html: out + html.slice(end), notices };
}
