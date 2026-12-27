// Tables an edit makes and changes. An edit works on the grid: rows,
// columns and cells, each with its element and the blocks in it. What comes out is a plan:
// which paragraphs the table has now, in order, and the cell each is in. The editor puts the
// paragraphs in and out, and gives the blocks their cells (setBlockStyle with `cell`); then
// the table is written, read again, and has the measures its elements give it (reform.ts).
import { drawnStyle } from './style';
import { parseDeclarations } from './css';
import { withStyle } from './dress';
import { stylesheetOf } from './reform';
import { TABLE_PARTS, tableStylesOf } from './tablestyles';
import { marked } from './format';
import { cellSource, copyOf, newBlockAfter, tableSource, type Block, type CellBorder, type CellPos, type Doc, type MadeTable, type TablePos, type Wrap } from './model';
import { BLOCK_ID } from './blockid';
import { formerElement, isMarkAttr, markOf, withMark, withoutWas, wasOf, withWas } from './was';
import { elementOf, mainTree } from './serialize';
import { cellIn, partOf, partsOf, textCells } from './tableparts';

export { cellIn };

type Side = 'top' | 'right' | 'bottom' | 'left';

interface GCell {
  row: number; col: number; rowSpan: number; colSpan: number;
  wrap: Wrap;
  node?: unknown;
  /** Its paragraphs, by id, those of tables inside it too. */
  blocks: number[];
  /** A cell with none takes one like this block's. */
  like?: number;
  border: Partial<Record<Side, CellBorder>>;
}
interface Grid { wrap: Wrap; lead: string; node?: unknown; cols: Wrap[]; rows: MadeTable['rows']; cells: GCell[] }

/** A paragraph that is not in the document yet: like a block of it, with nothing in it; or a block that goes to another place. */
export interface NewBlock { like: Omit<Block, 'id' | 'version'>; moved?: number }
export interface TablePlan {
  /** The table that is there now; null for a new one, which goes after `at` (or before it). */
  table: TablePos | null;
  at?: number; before?: boolean;
  blocks: { block: number | NewBlock; cell?: CellPos }[];
  /** Paragraphs of the text a new one takes in, instead of `at`: they follow each other. */
  over?: number[];
  /** Where the caret goes: a place in `blocks`. */
  caret: number;
}

/** A rectangle of cells, ends included. */
export interface CellRect { r1: number; c1: number; r2: number; c2: number }

export type TableEdit =
  | { type: 'insertRows'; at: CellRect; side: 'before' | 'after' }
  | { type: 'insertCols'; at: CellRect; side: 'before' | 'after' }
  /** `exact`: these alone, also where a cell reaches further, and at once, also when edits are recorded. */
  | { type: 'deleteRows'; at: CellRect; exact?: true }
  | { type: 'deleteCols'; at: CellRect; exact?: true }
  | { type: 'merge'; at: CellRect }
  | { type: 'split'; at: CellRect }
  /** Declarations for the cells, longhands: `background-color`, `vertical-align`, `padding-*`. */
  | { type: 'css'; at: CellRect; css: Record<string, string> }
  | { type: 'borders'; at: CellRect; which: 'all' | 'outer' | 'none'; border?: string }
  /** The first rows, down to these, stand again on every page; or none do. */
  | { type: 'head'; at: CellRect; on: boolean }
  /** The columns' widths, px, in order. */
  | { type: 'widths'; widths: number[] }
  /** Declarations for the table itself. */
  | { type: 'table'; css: Record<string, string> }
  /** A style of the document (tablestyles.ts), or none, and its parts: the cells' own lines and color go. */
  | { type: 'style'; className: string | null; parts: readonly string[] }
  /** Every cell gets a paragraph to write in. */
  | { type: 'fill' }
  /** Changes a reviewer left, taken or refused: these rows, these cells (row and column), and the look of the table. */
  | { type: 'settle'; accept: boolean; rows: number[]; cells: [number, number][]; look: boolean };

/** Who makes an edit that is recorded: rows and cells say they came or went, and what looks otherwise says how it was (was.ts). */
export interface Recorded { author: string; time: string }

/** The rectangle two cells of a table span, with every cell that reaches into it whole. */
export function rectOf(t: TablePos, a: CellPos, b: CellPos = a): CellRect {
  const r = { r1: Math.min(a.row, b.row), c1: Math.min(a.col, b.col), r2: Math.max(a.row + a.rowSpan, b.row + b.rowSpan) - 1, c2: Math.max(a.col + a.colSpan, b.col + b.colSpan) - 1 };
  return whole(t.cells, r);
}
function whole(cells: Pick<CellPos, 'row' | 'col' | 'rowSpan' | 'colSpan'>[], at: CellRect): CellRect {
  const r = { ...at };
  for (let more = true; more;) {
    more = false;
    for (const c of cells) {
      if (!touches(c, r)) continue;
      const n = { r1: Math.min(r.r1, c.row), c1: Math.min(r.c1, c.col), r2: Math.max(r.r2, c.row + c.rowSpan - 1), c2: Math.max(r.c2, c.col + c.colSpan - 1) };
      if (n.r1 !== r.r1 || n.c1 !== r.c1 || n.r2 !== r.r2 || n.c2 !== r.c2) { Object.assign(r, n); more = true; }
    }
  }
  return r;
}
export const touches = (c: Pick<CellPos, 'row' | 'col' | 'rowSpan' | 'colSpan'>, r: CellRect) => c.row <= r.r2 && c.row + c.rowSpan > r.r1 && c.col <= r.c2 && c.col + c.colSpan > r.c1;

/** The two cells' innermost common table, and the cell of it each is in. */
export function commonTable(a: Block, b: Block): { table: TablePos; a: CellPos; b: CellPos } | null {
  if (a.note !== undefined || b.note !== undefined) return null;
  for (let c = a.cell; c; c = c.table.parent) { const d = cellIn(b, c.table); if (d) return { table: c.table, a: c, b: d }; }
  return null;
}

/** The table as an edit sees it: from its own elements, or from those it was read from. */
function gridOf(doc: Doc, t: TablePos): Grid {
  const blocks = new Map<CellPos, number[]>(), texts = textCells(mainTree(doc)?.sources ?? []), m = partsOf(t)!;
  for (const b of doc.blocks) { const c = cellIn(b, t); if (c) (blocks.get(c) ?? blocks.set(c, []).get(c)!).push(b.id); }
  let like: number | undefined;
  const cells = t.cells.map((c): GCell => {
    const has = blocks.get(c) ?? [];
    like = has[0] ?? like;
    return { row: c.row, col: c.col, rowSpan: c.rowSpan, colSpan: c.colSpan, ...partOf(c, texts), blocks: has, like, border: { ...c.border } };
  });
  const first = doc.blocks.find((b) => cellIn(b, t))?.id;
  for (const c of cells) c.like ??= first;
  return { ...m, cols: [...m.cols], rows: [...m.rows], cells };
}

const css = (w: Wrap, d: Record<string, string>): Wrap => ({ ...w, attrs: withStyle(w.attrs, Object.entries(d).map(([k, v]) => `${k}: ${v}`)) });
const classOf = (w: Wrap) => (w.attrs.find((a) => a.name === 'class')?.value ?? '').split(/\s+/).filter(Boolean);
/** An element without these properties in its own style. */
const without = (w: Wrap, props: RegExp): Wrap => {
  const style = w.attrs.find((a) => a.name === 'style');
  if (!style) return w;
  const left = parseDeclarations(style.value).filter((d) => !props.test(d.property)).map((d) => `${d.property}: ${d.value}${d.important ? ' !important' : ''}`).join('; ');
  return { ...w, attrs: w.attrs.flatMap((a) => (a !== style ? [a] : left ? [{ ...a, value: left }] : [])) };
};
/** The style a table is in, and the parts of it that show. `said`: its look is on its cells, and this is where it came from. */
export function tableStyleOf(doc: Doc, t: TablePos): { className?: string; parts: string[]; said?: true; /** Its first row shows as a head, though it is not one. */ head?: true } {
  const w = partsOf(t)?.wrap, styles = new Set(tableStylesOf(stylesheetOf(doc)).map((s) => s.className));
  const find = (k: string[]) => { const className = k.find((x) => styles.has(x)); return { ...(className ? { className } : {}), parts: k.filter((x) => (TABLE_PARTS as readonly string[]).includes(x)) }; };
  if (!w) return { parts: [] };
  const on = find(classOf(w));
  const was = (w.attrs.find((a) => a.name === 'data-pagehtml-table-style')?.value ?? '').split(/\s+/).filter(Boolean);
  return on.className || !was.length ? on : { ...find(was), said: true, ...(was.includes('head') ? { head: true as const } : {}) };
}
const px = (n: number) => `${+n.toFixed(4)}px`;
const opposite: Record<Side, Side> = { top: 'bottom', bottom: 'top', left: 'right', right: 'left' };

/**
 * The plan of an edit; null when it changes nothing or cannot be. `used`: the columns' widths
 * on the page now, px. An edit that leaves no cell gives a plan without blocks: the table goes.
 */
export function planTable(doc: Doc, t: TablePos, e: TableEdit, used: number[], by?: Recorded): TablePlan | null {
  if (t.frame) return e.type === 'table' ? planFrame(doc, doc.blocks.filter((b) => cellIn(b, t)).map((b) => b.id), e.css, t) : null;
  const g = gridOf(doc, t), rtl = t.dir === 'rtl';
  const start: Side = rtl ? 'right' : 'left', end: Side = opposite[start];
  const at = 'at' in e ? ('exact' in e && e.exact ? e.at : whole(g.cells, e.at)) : { r1: 0, c1: 0, r2: g.rows.length - 1, c2: g.cols.length - 1 };
  let target: GCell | undefined;
  let changed = false;
  /** A cell of the same look, with nothing in it. */
  const blank = (c: GCell, to: Partial<GCell>): GCell => ({ ...c, wrap: bare(c.wrap), node: undefined, blocks: [], like: c.blocks[0] ?? c.like, border: { ...c.border }, rowSpan: 1, colSpan: 1, ...to });
  const bare = (w: Wrap): Wrap => { const x = withoutWas(w); return { ...x, attrs: x.attrs.filter((a) => a.name !== 'id' && a.name !== BLOCK_ID && !isMarkAttr(a.name)) }; };
  /** Every cell of the column was taken out, itself or with its row. */
  const struck = (k: number) => { const own = g.cells.filter((c) => c.col === k && c.colSpan === 1); return !!by && own.some((c) => markOf(c.wrap)?.kind === 'del') && own.every((c) => (markOf(c.wrap)?.kind ?? markOf(g.rows[c.row].wrap)?.kind) === 'del'); };
  const put = (w: Wrap, kind: 'ins' | 'del') => (by ? withMark(w, { kind, ...by }) : w);
  const first = { wrap: g.wrap, cols: g.cols, rows: new Map(g.rows.map((r) => [r, r.wrap])), cells: g.cells.map((c) => [c, c.wrap] as const) };
  const setBorder = (c: GCell, side: Side, b: CellBorder | undefined, as = b && `${px(b.width)} ${b.style ?? 'solid'} ${b.color}`) => {
    if (b) c.border[side] = b; else delete c.border[side];
    // Longhands: a shorthand of the cell's own style may stand before them.
    const [w, s, k] = b ? /^(\S+) (\S+) (.+)$/.exec(as!)!.slice(1) : ['0', 'none', ''];
    c.wrap = css(c.wrap, { [`border-${side}-width`]: w, [`border-${side}-style`]: s, ...(k ? { [`border-${side}-color`]: k } : {}) });
  };
  /** The columns share the table's width as they did, by these widths. */
  const share = (widths: number[]) => { const sum = widths.reduce((a, b) => a + b, 0); if (sum > 0) g.cols = g.cols.map((c, i) => css(c, { width: `${+(widths[i] / sum * 100).toFixed(5)}%` })); };
  /** The table's own width, by a factor. */
  const scale = (by: number) => {
    const w = t.fixed?.width;
    if (w === undefined) return;
    const pct = (p: number) => `${+(p * by).toFixed(4)}%`;
    g.wrap = css(g.wrap, { width: typeof w === 'number' ? px(w * by) : w.px !== undefined ? `min(${px(w.px * by)}, ${pct(w.pct)})` : pct(w.pct) });
  };

  // Lines two cells share are said by the style. An edit of lines says them all on the cells, each once, as they are drawn.
  const joined = !!t.collapsed && e.type !== 'borders' && e.type !== 'merge' && e.type !== 'split';
  if (t.collapsed && !joined) {
    g.wrap = css(g.wrap, { 'border-collapse': 'separate', 'border-spacing': '0' });
    for (const c of g.cells) for (const s of ['top', 'bottom', 'left', 'right'] as const) setBorder(c, s, c.border[s]);
  }
  switch (e.type) {
    case 'fill': if (g.cells.every((c) => c.blocks.length)) return null; break;
    case 'insertRows': {
      // As many as those that stand: rows that were taken out are not counted.
      const n = Math.max(1, g.rows.slice(at.r1, at.r2 + 1).filter((r) => !by || markOf(r.wrap)?.kind !== 'del').length), R = e.side === 'before' ? at.r1 : at.r2 + 1, ref = e.side === 'before' ? at.r1 : at.r2;
      const model = g.rows[ref], next = g.rows[R];
      // After the last row of the head comes the body.
      const group = e.side === 'after' && model.group.tag === 'thead' && next?.group !== model.group ? next?.group ?? { tag: 'tbody', attrs: [] } : model.group;
      const add: GCell[] = [];
      let across = false;
      for (const c of g.cells) {
        if (c.row < R && c.row + c.rowSpan > R) { c.rowSpan += n; across = true; continue; }
        if (c.row <= ref && c.row + c.rowSpan > ref) for (let k = 0; k < n; k++) add.push(blank(c, { row: R + k, col: c.col, colSpan: c.colSpan }));
      }
      // Where a column was taken out, a new row has no cell either.
      for (const c of add) if (Array.from({ length: c.colSpan }, (_, k) => struck(c.col + k)).every(Boolean)) c.wrap = put(c.wrap, 'del');
      for (const c of g.cells) if (c.row >= R) c.row += n;
      g.rows.splice(R, 0, ...Array.from({ length: n }, () => ({ wrap: put(across ? css(bare(model.wrap), { height: 'auto' }) : bare(model.wrap), 'ins'), group })));
      if (across) for (let r = 0; r < g.rows.length; r++) flat(r);
      g.cells.push(...add);
      target = add.sort(order)[0];
      break;
    }
    case 'insertCols': {
      const n = Math.max(1, g.cols.filter((_, k) => k >= at.c1 && k <= at.c2 && !struck(k)).length), C = e.side === 'before' ? at.c1 : at.c2 + 1, ref = e.side === 'before' ? at.c1 : at.c2;
      const add: GCell[] = [];
      for (const c of g.cells) {
        if (c.col < C && c.col + c.colSpan > C) { c.colSpan += n; continue; }
        if (c.col <= ref && c.col + c.colSpan > ref) for (let k = 0; k < n; k++) add.push(blank(c, { row: c.row, col: C + k, rowSpan: c.rowSpan }));
      }
      for (const c of add) if (markOf(g.rows[c.row].wrap)?.kind !== 'ins') c.wrap = put(c.wrap, 'ins');
      for (const c of g.cells) if (c.col >= C) c.col += n;
      g.cols.splice(C, 0, ...Array.from({ length: n }, () => bare(g.cols[ref])));
      if (t.fixed) { const w = [...used]; w.splice(C, 0, ...Array.from({ length: n }, () => used[ref])); share(w); }
      g.cells.push(...add);
      target = add.filter((c) => c.row <= at.r1 && c.row + c.rowSpan > at.r1).sort(order)[0] ?? add[0];
      break;
    }
    case 'deleteRows':
      if (by && !e.exact) { g.rows = g.rows.map((r, i) => (i < at.r1 || i > at.r2 || markOf(r.wrap) ? r : { ...r, wrap: put(r.wrap, 'del') })); break; }
      if (dropRows(at.r1, at.r2, e.exact)) return { table: t, blocks: [], caret: 0 };
      target = near(Math.min(at.r1, g.rows.length - 1), at.c1);
      break;
    case 'deleteCols':
      if (by && !e.exact) { for (const c of g.cells) if (c.col >= at.c1 && c.col + c.colSpan - 1 <= at.c2 && !markOf(c.wrap) && markOf(g.rows[c.row].wrap)?.kind !== 'del') c.wrap = put(c.wrap, 'del');
        // A cell across columns goes with the last of them.
        for (const c of g.cells) if (c.colSpan > 1 && !markOf(c.wrap) && markOf(g.rows[c.row].wrap)?.kind !== 'del' && Array.from({ length: c.colSpan }, (_, k) => struck(c.col + k)).every(Boolean)) c.wrap = put(c.wrap, 'del');
        break;
      }
      // Columns that came in by an edit left the table as wide as it was, and so when they go.
      if (dropCols(at.c1, at.c2, e.exact)) return { table: t, blocks: [], caret: 0 };
      target = near(at.r1, Math.min(at.c1, g.cols.length - 1));
      break;
    case 'settle': {
      const rows = new Set(e.rows.map((r) => g.rows[r])), cells = new Set(g.cells.filter((c) => e.cells.some(([r, k]) => r === c.row && k === c.col))), gone = (m: ReturnType<typeof markOf>) => !!m && (m.kind === 'del') === e.accept;
      const outRows = g.rows.filter((r) => rows.has(r) && gone(markOf(r.wrap))), out = new Set([...cells].filter((c) => gone(markOf(c.wrap))));
      g.rows = g.rows.map((r) => (rows.has(r) && !outRows.includes(r) ? { ...r, wrap: withMark(r.wrap) } : r));
      for (const c of cells) if (!out.has(c)) c.wrap = withMark(c.wrap);
      for (let r = g.rows.length - 1; r >= 0; r--) if (outRows.includes(g.rows[r])) { let a = r; while (a > 0 && outRows.includes(g.rows[a - 1])) a--; if (dropRows(a, r, !e.accept)) return { table: t, blocks: [], caret: 0 }; r = a; }
      // Columns all of whose cells go; then single ones, and the rest of their rows closes up.
      const whole1 = (k: number) => { const in1 = g.cells.filter((c) => c.col <= k && c.col + c.colSpan > k); return in1.some((c) => out.has(c)) && in1.every((c) => out.has(c) || c.colSpan > 1); };
      for (let k = g.cols.length - 1; k >= 0; k--) if (whole1(k)) { let a = k; while (a > 0 && whole1(a - 1)) a--; if (dropCols(a, k, !e.accept)) return { table: t, blocks: [], caret: 0 }; k = a; }
      for (const c of [...g.cells].filter((c) => out.has(c)).sort((x, y) => y.col - x.col)) {
        g.cells = g.cells.filter((x) => x !== c);
        if (c.rowSpan === 1) for (const x of g.cells) if (x.row === c.row && x.rowSpan === 1 && x.col > c.col) x.col -= c.colSpan;
      }
      if (!g.cells.length) return { table: t, blocks: [], caret: 0 };
      if (e.look) {
        const f = e.accept ? withoutWas : formerElement;
        g.wrap = f(g.wrap); g.cols = g.cols.map(f); g.rows = g.rows.map((r) => ({ ...r, wrap: f(r.wrap) }));
        for (const c of g.cells) c.wrap = f(c.wrap);
      }
      target = g.cells[0];
      break;
    }
    case 'merge': {
      const inside = g.cells.filter((c) => touches(c, at)).sort(order);
      if (inside.length < 2) return null;
      const [first, ...rest] = inside;
      const said = (id: number) => { const b = doc.get(id); return b.text.trim() !== '' || !!b.cell?.table.parent && cellIn(b, t) !== b.cell; };
      const all = inside.flatMap((c) => c.blocks), full = all.filter(said);
      const kept = full.length ? full : all.slice(0, 1);
      const line = (side: Side) => inside.find((c) => c.border[side] && (side === 'top' ? c.row === at.r1 : side === 'bottom' ? c.row + c.rowSpan - 1 === at.r2 : side === start ? c.col === at.c1 : c.col + c.colSpan - 1 === at.c2))?.border[side];
      const lines = (['top', 'bottom', 'left', 'right'] as const).map((s) => [s, line(s)] as const);
      Object.assign(first, { rowSpan: at.r2 - at.r1 + 1, colSpan: at.c2 - at.c1 + 1, blocks: kept });
      for (const [s, b] of lines) if (JSON.stringify(b) !== JSON.stringify(first.border[s])) setBorder(first, s, b);
      g.cells = g.cells.filter((c) => !rest.includes(c));
      if (first.rowSpan > 1) for (let r = 0; r < g.rows.length; r++) flat(r);
      target = first;
      break;
    }
    case 'split': {
      const wide = g.cells.filter((c) => touches(c, at) && (c.rowSpan > 1 || c.colSpan > 1));
      if (!wide.length) return null;
      for (const c of wide) {
        const { row, col, rowSpan, colSpan, border } = c;
        const line = Object.values(border)[0];
        const parts: GCell[] = [];
        for (let r = row; r < row + rowSpan; r++) for (let k = col; k < col + colSpan; k++) {
          const x = r === row && k === col ? Object.assign(c, { rowSpan: 1, colSpan: 1 }) : blank(c, { row: r, col: k, border: { ...border } });
          if (x !== c) g.cells.push(x);
          parts.push(x);
        }
        // Between the parts the line that is around them, once.
        for (const x of parts) for (const s of ['bottom', end] as const) {
          const edge = s === 'bottom' ? x.row === row + rowSpan - 1 : x.col === col + colSpan - 1;
          if (!edge && line && !x.border[s]) setBorder(x, s, line);
        }
      }
      target = wide[0];
      break;
    }
    case 'css': for (const c of g.cells) if (touches(c, at)) c.wrap = css(c.wrap, e.css); break;
    case 'table': g.wrap = css(g.wrap, e.css); break;
    case 'style': {
      const styles = new Set(tableStylesOf(stylesheetOf(doc)).map((s) => s.className)), was = classOf(g.wrap), put = (w: Wrap, name: string, value: string): Wrap => ({ ...w, attrs: [...w.attrs.filter((a) => a.name !== name), ...(value ? [{ name, value }] : [])] });
      const keep = was.filter((k) => !styles.has(k) && !(TABLE_PARTS as readonly string[]).includes(k));
      g.wrap = put(put(without(g.wrap, /^(?:border|border-collapse|border-spacing)$/), 'class', [...keep, ...(e.className ? [e.className, ...e.parts] : [])].join(' ')), 'data-pagehtml-table-style', '');
      // Each cell drew its lines alone, and they leave with the space that kept them apart.
      for (const c of g.cells) c.wrap = without(c.wrap, /^(?:border(?:-.+)?|background(?:-color)?)$/);
      if (!e.className) g.wrap = css(g.wrap, { 'border-spacing': '0' });
      break;
    }
    case 'borders': {
      const m = /^(\S+?)(px|pt) (\S+) (.+)$/.exec(e.border ?? '0.5pt solid #000')!, line: CellBorder = { width: +m[1] * (m[2] === 'pt' ? 96 / 72 : 1), color: m[4], ...(drawnStyle(m[3]) ? { style: drawnStyle(m[3]) } : {}) };
      const said = e.border ?? '0.5pt solid #000';
      for (const c of g.cells) {
        const edges: [Side, boolean, number, number][] = [['top', c.row === at.r1, c.row - 1, c.col], ['bottom', c.row + c.rowSpan - 1 === at.r2, c.row + c.rowSpan, c.col], [start, c.col === at.c1, c.row, c.col - 1], [end, c.col + c.colSpan - 1 === at.c2, c.row, c.col + c.colSpan]];
        if (!touches(c, at)) {
          // The line a neighbour draws at the edge of these cells is theirs to say.
          for (const [s, , r, k] of edges) if (c.border[s] && r >= at.r1 && r <= at.r2 && k >= at.c1 && k <= at.c2) setBorder(c, s, undefined);
          continue;
        }
        for (const [s, edge] of edges) {
          const want = e.which === 'all' ? edge || s === 'bottom' || s === end : e.which === 'outer' && edge;
          if (want) setBorder(c, s, line, said); else if (c.border[s]) setBorder(c, s, undefined);
        }
      }
      break;
    }
    case 'head': {
      // Whole rows alone: a cell that goes on under them would be cut by the head's end.
      const n = e.on ? at.r2 + 1 : 0;
      if (g.cells.some((c) => c.row < n && c.row + c.rowSpan > n) || n === g.rows.length || g.rows.some((r) => r.group.tag === 'tfoot' && g.rows.indexOf(r) < n)) return null;
      const head = g.rows.find((r) => r.group.tag === 'thead')?.group ?? { tag: 'thead', attrs: [] }, body = g.rows.find((r) => r.group.tag === 'tbody')?.group ?? { tag: 'tbody', attrs: [] };
      if (g.rows.every((r, i) => (r.group.tag === 'thead') === i < n)) return null;
      g.rows = g.rows.map((r, i) => (i < n ? { ...r, group: head } : r.group.tag === 'thead' ? { ...r, group: body } : r));
      break;
    }
    case 'widths': {
      if (e.widths.length !== g.cols.length) return null;
      const sum = e.widths.reduce((a, b) => a + b, 0), was = used.reduce((a, b) => a + b, 0);
      if (!t.fixed) g.wrap = css(g.wrap, { 'table-layout': 'fixed', width: `min(${px(sum + t.spacing[0] * (t.cols + 1))}, 100%)` });
      else if (Math.abs(sum - was) > 0.01) scale(sum / was);
      share(e.widths);
      break;
    }
  }
  /** Rows out of the grid. True: none is left. `still`: an edit that put them in is taken back, and they leave nothing to those beside them. */
  function dropRows(r1: number, r2: number, still = false): boolean {
    const n = r2 - r1 + 1;
    changed = true;
    if (n === g.rows.length) return true;
    // The line above the rows that go is the line above the ones that come up, and so below.
    const edge = (r: number, side: Side) => (col: number) => g.cells.find((c) => c.col <= col && c.col + c.colSpan > col && (side === 'top' ? c.row === r : c.row + c.rowSpan - 1 === r))?.border[side];
    const top = !still && r1 === 0 && !joined ? edge(0, 'top') : undefined, bottom = !still && r2 === g.rows.length - 1 && !joined ? edge(r2, 'bottom') : undefined;
    const lines = g.cols.map((_, k) => [top?.(k), bottom?.(k)]);
    g.cells = g.cells.filter((c) => c.row < r1 || c.row + c.rowSpan - 1 > r2);
    for (const c of g.cells) {
      const last = c.row + c.rowSpan - 1, from = c.row > r2 ? c.row - n : Math.min(c.row, r1), to = last > r2 ? last - n : Math.min(last, r1 - 1);
      c.row = from; c.rowSpan = to - from + 1;
    }
    g.rows.splice(r1, n);
    for (const c of g.cells) {
      const [a, z] = lines[c.col];
      if (a && c.row === 0 && !c.border.top) setBorder(c, 'top', a);
      if (z && c.row + c.rowSpan === g.rows.length && !c.border.bottom) setBorder(c, 'bottom', z);
    }
    return false;
  }
  /** Columns out of the grid. True: none is left. `still`: as for rows; that edit kept the table's width. */
  function dropCols(c1: number, c2: number, still = false): boolean {
    const n = c2 - c1 + 1;
    changed = true;
    if (n === g.cols.length) return true;
    const edge = (k: number, side: Side) => (row: number) => g.cells.find((c) => c.row <= row && c.row + c.rowSpan > row && (side === start ? c.col === k : c.col + c.colSpan - 1 === k))?.border[side];
    const a = !still && c1 === 0 && !joined ? edge(0, start) : undefined, z = !still && c2 === g.cols.length - 1 && !joined ? edge(c2, end) : undefined;
    const lines = g.rows.map((_, r) => [a?.(r), z?.(r)]);
    g.cells = g.cells.filter((c) => c.col < c1 || c.col + c.colSpan - 1 > c2);
    for (const c of g.cells) {
      const last = c.col + c.colSpan - 1, from = c.col > c2 ? c.col - n : Math.min(c.col, c1), to = last > c2 ? last - n : Math.min(last, c1 - 1);
      c.col = from; c.colSpan = to - from + 1;
    }
    g.cols.splice(c1, n);
    if (t.fixed) { const sum = used.reduce((x, y) => x + y, 0); used = used.filter((_w, k) => k < c1 || k > c2); share(used); if (!still) scale(used.reduce((x, y) => x + y, 0) / sum); }
    for (const c of g.cells) {
      const [x, y] = lines[c.row];
      if (x && c.col === 0 && !c.border[start]) setBorder(c, start, x);
      if (y && c.col + c.colSpan === g.cols.length && !c.border[end]) setBorder(c, end, y);
    }
    return false;
  }
  /** No height for a row a cell goes across: browsers share it out differently. */
  function flat(r: number) { if (g.cells.some((c) => c.rowSpan > 1 && c.row <= r && c.row + c.rowSpan > r) && t.rowMin?.some(Boolean)) { const was = first.rows.get(g.rows[r]); g.rows[r] = { ...g.rows[r], wrap: css(g.rows[r].wrap, { height: 'auto' }) }; if (was) first.rows.set(g.rows[r], was); } }
  function near(r: number, k: number) { return g.cells.filter((c) => c.row <= r && c.row + c.rowSpan > r && c.col <= k && c.col + c.colSpan > k)[0]; }
  // A line two cells share is drawn once: the upper cell and the one at the start draw it.
  if (!joined && e.type !== 'style' && e.type !== 'css' && e.type !== 'fill' && e.type !== 'widths' && !(e.type === 'settle' && !changed) && !(by && /^delete/.test(e.type) && !changed)) for (const c of g.cells) {
    for (const [side, r, k] of [['top', c.row - 1, c.col], [start, c.row, c.col - 1]] as [Side, number, number][]) {
      if (!c.border[side]) continue;
      const by = near(r, k);
      if (by?.border[opposite[side]]) setBorder(c, side, undefined);
    }
  }
  // What looks otherwise says how it was: when edits are recorded, and where one says it already.
  // Rows and columns that come take lines and heights from those beside them.
  if (/^(css|borders|table|style|widths|insertRows|insertCols)$/.test(e.type) || ('exact' in e && e.exact)) {
    const told = (was: Wrap, now: Wrap) => { const has = by ?? wasOf(was); return was === now || !has || markOf(was)?.kind === 'ins' ? now : withWas(was, now, has.author, has.time, (e.type === 'widths' || e.type === 'insertCols') && was.tag === 'col' ? ['width'] : []); };
    g.wrap = told(first.wrap, g.wrap);
    if (g.cols.length === first.cols.length) g.cols = g.cols.map((c, i) => told(first.cols[i], c));
    for (const [c, was] of first.cells) if (g.cells.includes(c) && markOf(g.rows[c.row].wrap)?.kind !== 'ins') c.wrap = told(was, c.wrap);
    g.rows = g.rows.map((r) => { const was = first.rows.get(r); return was ? { ...r, wrap: told(was, r.wrap) } : r; });
  }
  return finish(doc, t, g, target);
}

/**
 * What waits for an answer in a table: rows and cells that came or went, by who
 * did it and by place, and how it looked, all of one writer's as one.
 */
export interface TableChange { kind: 'ins' | 'del' | 'look'; of: 'rows' | 'cells' | 'table'; author: string; time: string; rows: number[]; cells: CellPos[]; says?: string[] }
export function tableChanges(t: TablePos): TableChange[] {
  const m = t.reviewed && partsOf(t), out: TableChange[] = [];
  if (!m) return out;
  m.rows.forEach((r, i) => {
    const k = markOf(r.wrap), last = out[out.length - 1];
    if (!k) return;
    if (last?.rows[last.rows.length - 1] === i - 1 && last.kind === k.kind && last.author === k.author) last.rows.push(i); else out.push({ ...k, of: 'rows', rows: [i], cells: [] });
  });
  for (const c of out) c.cells = t.cells.filter((x) => c.rows.includes(x.row));
  const cells = t.cells.flatMap((c) => { const k = markOf(partOf(c).wrap); return k ? [{ c, k }] : []; }).sort((a, b) => a.c.col - b.c.col || a.c.row - b.c.row);
  let last: TableChange | undefined;
  for (const { c, k } of cells) {
    if (last && last.kind === k.kind && last.author === k.author && last.cells.some((x) => x.col + x.colSpan >= c.col)) last.cells.push(c); else out.push(last = { ...k, of: 'cells', rows: [], cells: [c] });
  }
  const looks = new Map<string, TableChange>();
  const see = (w: Wrap, on: CellPos[]) => {
    const was = wasOf(w);
    if (!was) return;
    const x = looks.get(was.author) ?? looks.set(was.author, { kind: 'look', of: 'table', author: was.author, time: was.time, rows: [], cells: [], says: [] }).get(was.author)!;
    x.cells.push(...on);
    if (was.time > x.time) x.time = was.time;
    for (const p of [...was.css.keys(), ...(was.class !== undefined ? ['class'] : []), ...(was.dir !== undefined ? ['dir'] : [])]) if (!x.says!.includes(p)) x.says!.push(p);
  };
  for (const w of [m.wrap, ...m.cols]) see(w, []);
  m.rows.forEach((r, i) => see(r.wrap, t.cells.filter((c) => c.row === i)));
  for (const c of t.cells) see(partOf(c).wrap, [c]);
  for (const x of looks.values()) { if (!x.cells.length) x.cells = t.cells; out.push(x); }
  return out;
}

const order = (a: Pick<GCell, 'row' | 'col'>, b: Pick<GCell, 'row' | 'col'>) => a.row - b.row || a.col - b.col;

/** The places the cells have, as the model says them, and the paragraphs in their order. */
function finish(doc: Doc, t: TablePos | null, g: Grid, target?: GCell, fresh?: Pick<TablePos, 'dir' | 'placeDir' | 'parent'>): TablePlan {
  const made: MadeTable = { wrap: g.wrap, lead: g.lead, cols: g.cols, rows: g.rows, ...(g.node ? { node: g.node } : {}) };
  const table: TablePos = {
    id: t?.id ?? 0, dir: t?.dir ?? fresh!.dir, placeDir: t?.placeDir ?? fresh!.placeDir, spacing: t?.spacing ?? [0, 0], insetLeft: t?.insetLeft ?? 0, insetRight: t?.insetRight ?? 0,
    rows: g.rows.length, cols: g.cols.length, headRows: g.rows.filter((r) => r.group.tag === 'thead').length, cells: [], marginBefore: t?.marginBefore ?? 0, marginAfter: t?.marginAfter ?? 0, made,
  };
  const parent = t ? t.parent : fresh!.parent;
  if (parent) table.parent = parent;
  const blocks: TablePlan['blocks'] = [];
  let caret = 0;
  g.cells.sort(order);
  // The paragraphs that stay as they are: the longest row of them that is in the document's order.
  const stay = increasing(g.cells.flatMap((c) => c.blocks), (id) => doc.indexOf(id));
  for (const c of g.cells) {
    const cell: CellPos = { table, row: c.row, col: c.col, rowSpan: c.rowSpan, colSpan: c.colSpan, paddingTop: 0, paddingBottom: 0, paddingLeft: 0, paddingRight: 0, align: 'middle', made: { wrap: c.wrap, ...(c.node ? { node: c.node } : {}) } };
    table.cells.push(cell);
    if (c === target) caret = blocks.length;
    // Tables inside the cell: the same ones, in the cell as it is now.
    const inner = new Map<TablePos, TablePos>(), cells = new Map<CellPos, CellPos>();
    const into = (x: CellPos | undefined): CellPos => {
      if (!x || x.table === t) return cell;
      if (!inner.has(x.table)) {
        const n: TablePos = { ...x.table, parent: into(x.table.parent), cells: [] };
        inner.set(x.table, n);
        const src = tableSource.get(x.table);
        if (src) tableSource.set(n, src);
        for (const y of x.table.cells) { const z = { ...y, table: n }; n.cells.push(z); cells.set(y, z); const s = cellSource.get(y); if (s) cellSource.set(z, s); }
      }
      return cells.get(x)!;
    };
    for (const id of c.blocks) blocks.push({ block: stay.has(id) ? id : { like: whole1(doc.get(id)), moved: id }, cell: into(doc.get(id).cell) });
    if (!c.blocks.length) blocks.push({ block: { like: emptyLike(doc, c.like!) }, cell });
  }
  return { table: t, blocks, caret };
}

/** A block to stand at another place, as it is. */
function whole1(b: Block): Omit<Block, 'id' | 'version'> { const { id: _i, version: _v, source, ...rest } = b; return { ...rest, ...(source ? { source: copyOf(source) } : {}), runs: b.runs?.map((r) => ({ ...r })) }; }

/** An empty paragraph in the look of a block, out of its list. */
export function emptyLike(doc: Doc, id: number): Omit<Block, 'id' | 'version'> {
  const b = doc.get(id), n = newBlockAfter(doc, id), w = elementOf(b);
  if (!marked(doc, b) && n.type !== 'li' && w?.tag !== 'li') return n;
  const { list: _l, element: _e, ...rest } = n;
  return { ...rest, type: 'p', element: { tag: 'p', attrs: [] } };
}

/** Of these, the most that stand in a rising order: the others are the ones that move. */
function increasing(ids: number[], at: (id: number) => number): Set<number> {
  const tails: number[] = [], prev: number[] = [], n = ids.map(at);
  n.forEach((x, i) => {
    let a = 0, z = tails.length;
    while (a < z) { const m = (a + z) >> 1; if (n[tails[m]] < x) a = m + 1; else z = m; }
    prev[i] = a ? tails[a - 1] : -1;
    tails[a] = i;
  });
  const out = new Set<number>();
  for (let i = tails[tails.length - 1] ?? -1; i >= 0; i = prev[i]) out.add(ids[i]);
  return out;
}

/**
 * A box around paragraphs, with the text beside it: `div` with `float`. `t`: the one they
 * are in, whose declarations change. Null: what cannot be in one.
 */
export function planFrame(doc: Doc, ids: number[], d: Record<string, string>, t: TablePos | null = null): TablePlan | null {
  const bs = ids.map((id) => doc.get(id)), first = bs[0];
  if (!first || (!t && bs.some((b, i) => b.note !== undefined || b.cell || b.multicol !== first.multicol || (i > 0 && doc.indexOf(b.id) !== doc.indexOf(bs[i - 1].id) + 1)))) return null;
  const was = t ? partsOf(t) : undefined, wrap = css(was?.wrap ?? { tag: 'div', attrs: [] }, d);
  const table: TablePos = {
    id: t?.id ?? 0, dir: t?.dir ?? first.dir, placeDir: t?.placeDir ?? first.dir, spacing: [0, 0], insetLeft: t?.insetLeft ?? 0, insetRight: t?.insetRight ?? 0, rows: 1, cols: 1, headRows: 0, cells: [], marginBefore: 0, marginAfter: 0, frame: true,
    // Its place is read from its element again (reform.ts); this says only which kind it is.
    ...((d.position ? d.position === 'absolute' : t?.place) ? { place: t?.place ?? { x: { from: 'column', at: 0 }, y: { from: 'paragraph', at: 0 }, z: 0 } } : { float: /right/.test(d.float ?? t?.float ?? '') ? 'right' as const : 'left' as const }), made: { wrap, lead: '', cols: [], rows: [], ...(was?.node ? { node: was.node } : {}) },
  };
  const cell: CellPos = { table, row: 0, col: 0, rowSpan: 1, colSpan: 1, paddingTop: 0, paddingBottom: 0, paddingLeft: 0, paddingRight: 0, align: 'top', made: { wrap, ...(was?.node ? { node: was.node } : {}) } };
  table.cells.push(cell);
  return { table: t, blocks: ids.map((block) => ({ block, cell })), caret: 0, ...(t ? {} : { at: ids[0], before: true, over: ids }) };
}
/** Its paragraphs back in the text, where the box was. */
export function planUnframe(doc: Doc, t: TablePos): TablePlan | null {
  const bs = doc.blocks.filter((b) => cellIn(b, t));
  if (!t.frame || bs.some((b) => b.cell!.table !== t)) return null;
  return { table: t, blocks: bs.map((b) => ({ block: { like: { ...whole1(b), cell: undefined }, moved: b.id } })), caret: 0 };
}

/**
 * A table without lines in place of paragraphs that follow each other: `cols`, shares of its width, and cells with
 * their own text. `pad`: the declarations of a cell. Null: they are not of the text itself.
 */
export function planLaid(doc: Doc, ids: number[], cols: number[], rows: { span: number; css: string; text: string; runs: NonNullable<Block['runs']> }[][]): TablePlan | null {
  const first = doc.get(ids[0]);
  if (!rows.length || ids.some((id, i) => { const b = doc.get(id); return b.note !== undefined || b.endnote !== undefined || !!b.cell || b.multicol !== first.multicol || (i > 0 && doc.indexOf(id) !== doc.indexOf(ids[i - 1]) + 1); })) return null;
  const body: Wrap = { tag: 'tbody', attrs: [] }, like = emptyLike(doc, ids[0]);
  const g: Grid = {
    wrap: { tag: 'table', attrs: [{ name: 'dir', value: first.dir }, { name: 'style', value: 'table-layout: fixed; width: 100%; border-spacing: 0' }] }, lead: '',
    cols: cols.map((c) => ({ tag: 'col', attrs: [{ name: 'style', value: `width: ${+(c * 100).toFixed(5)}%` }] })), rows: rows.map(() => ({ wrap: { tag: 'tr', attrs: [] }, group: body })), cells: [],
  };
  rows.forEach((r, row) => { let col = 0; for (const c of r) { g.cells.push({ row, col, rowSpan: 1, colSpan: c.span, wrap: { tag: 'td', attrs: [{ name: 'style', value: c.css }] }, blocks: [], like: ids[0], border: {} }); col += c.span; } });
  const p = finish(doc, null, g, g.cells[0], { dir: first.dir, placeDir: first.dir }), said = rows.flat();
  return { ...p, blocks: p.blocks.map((x, i) => ({ ...x, block: { like: { ...like, text: said[i].text, runs: said[i].runs.length ? said[i].runs : like.runs } } })), at: ids[0], before: true, over: ids };
}

const CELL = 'padding: 0 5.4pt; vertical-align: top';
/** A new table with lines, as wide as its place: put after block `at`, or before it. */
export function planNewTable(doc: Doc, at: number, before: boolean, rows: number, cols: number, by?: Recorded): TablePlan | null {
  const b = doc.get(at);
  if (b.note !== undefined || rows < 1 || cols < 1) return null;
  const body: Wrap = { tag: 'tbody', attrs: [] }, end: Side = b.dir === 'rtl' ? 'left' : 'right', start = opposite[end];
  const like = emptyLike(doc, at), base: Omit<Block, 'id' | 'version'> = { ...like, ...(like.element || like.type !== 'p' ? {} : {}) };
  const g: Grid = {
    wrap: { tag: 'table', attrs: [{ name: 'dir', value: b.dir }, { name: 'style', value: 'table-layout: fixed; width: 100%; border-spacing: 0' }] }, lead: '',
    cols: Array.from({ length: cols }, () => ({ tag: 'col', attrs: [{ name: 'style', value: `width: ${+(100 / cols).toFixed(5)}%` }] })),
    rows: Array.from({ length: rows }, () => ({ wrap: by ? withMark({ tag: 'tr', attrs: [] }, { kind: 'ins', ...by }) : { tag: 'tr', attrs: [] }, group: body })), cells: [],
  };
  for (let row = 0; row < rows; row++) for (let col = 0; col < cols; col++) {
    const sides = [row === 0 && 'top', col === 0 && start, 'bottom', end].filter(Boolean) as Side[];
    g.cells.push({ row, col, rowSpan: 1, colSpan: 1, wrap: { tag: 'td', attrs: [{ name: 'style', value: `${CELL}; ${sides.map((s) => `border-${s}: 0.5pt solid #000`).join('; ')}` }] }, blocks: [], like: at, border: {} });
  }
  const p = finish(doc, null, g, g.cells[0], { dir: b.dir, placeDir: b.dir, ...(b.cell ? { parent: b.cell } : {}) });
  return { ...p, blocks: p.blocks.map((x) => ({ ...x, block: { like: base } })), at, before };
}
