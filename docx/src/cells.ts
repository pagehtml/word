// A table's style in Word says how the text in its cells looks, and how some of its rows and
// columns do: a first row in bold, bands of color. It stands between the document's defaults and
// the paragraph's own style (ECMA-376, §17.7.2), so it is written here into each paragraph, run
// and cell it reaches, where nothing nearer says otherwise: the rest of the converter reads
// what a paragraph itself says. "Table Grid", the style of nearly every table, is what closes the
// space after a paragraph in a cell.
import { readParaProps, readRunProps, type ParaProps, type RunProps, type Styles } from './word';

const attr = (t: string, name: string) => t.match(new RegExp(` w:${name}="([^"]*)"`))?.[1];

/** What a table style says of all its cells, or of some of them. */
interface Part { ppr: string; rpr: string; tcpr: string }
interface TableLook { all: Part[]; some: Map<string, Part[]>; rowBand: number; colBand: number }

const partOf = (xml: string): Part => {
  const ppr = xml.match(/<w:pPr>[\s\S]*?<\/w:pPr>/)?.[0] ?? '';
  return { ppr, rpr: xml.replace(ppr, '').match(/<w:rPr>[\s\S]*?<\/w:rPr>/)?.[0] ?? '', tcpr: xml.match(/<w:tcPr>[\s\S]*?<\/w:tcPr>/)?.[0] ?? '' };
};

/** The table styles of a file, each with those it is based on under it. */
function looksOf(stylesXml: string) {
  const xml = new Map<string, string>();
  let byDefault: string | undefined;
  for (const m of stylesXml.matchAll(/<w:style ([^>]*w:type="table"[^>]*)>[\s\S]*?<\/w:style>/g)) {
    const id = attr(` ${m[1]}`, 'styleId');
    if (!id) continue;
    xml.set(id, m[0]);
    if (/ w:default="(?:1|true|on)"/.test(` ${m[1]}`)) byDefault = id;
  }
  const made = new Map<string, TableLook>();
  return (id: string | undefined): TableLook | undefined => {
    const own = id !== undefined && xml.has(id) ? id : byDefault;
    if (own === undefined) return undefined;
    const had = made.get(own);
    if (had) return had;
    const out: TableLook = { all: [], some: new Map(), rowBand: 1, colBand: 1 }, seen = new Set<string>();
    const chain: string[] = [];
    for (let at: string | undefined = own; at && !seen.has(at) && xml.has(at); at = xml.get(at)!.match(/<w:basedOn w:val="([^"]+)"/)?.[1]) { seen.add(at); chain.unshift(xml.get(at)!); }
    for (const x of chain) {
      out.all.push(partOf(x.replace(/<w:tblStylePr [\s\S]*?<\/w:tblStylePr>/g, '')));
      for (const m of x.matchAll(/<w:tblStylePr [^>]*w:type="(\w+)"[^>]*>([\s\S]*?)<\/w:tblStylePr>/g)) out.some.set(m[1], [...(out.some.get(m[1]) ?? []), partOf(m[2])]);
      out.rowBand = +(x.match(/<w:tblStyleRowBandSize w:val="(\d+)"/)?.[1] ?? out.rowBand) || 1;
      out.colBand = +(x.match(/<w:tblStyleColBandSize w:val="(\d+)"/)?.[1] ?? out.colBand) || 1;
    }
    made.set(own, out);
    return out;
  };
}

interface Table { look?: TableLook; on: Record<'firstRow' | 'lastRow' | 'firstColumn' | 'lastColumn' | 'hBand' | 'vBand', boolean>; rows: number[]; row: number; col: number; parts: Part[]; cached: Map<string, Set1> }
interface Set1 { para: [string, string][]; spacing: Record<string, string>; ind: Record<string, string>; run: [string, string][]; paraProps: ParaProps; runProps: RunProps }

/** What the parts say together, the later over the earlier, as elements to put in and the attributes of the two that hold several properties. */
function together(parts: Part[]): Set1 {
  const para = new Map<string, string>(), run = new Map<string, string>(), spacing: Record<string, string> = {}, ind: Record<string, string> = {};
  const attrs = (t: string) => Object.fromEntries([...t.matchAll(/ w:(\w+)="([^"]*)"/g)].map((m) => [m[1], m[2]]));
  for (const p of parts) {
    for (const m of p.ppr.slice(7, -8).matchAll(/<w:(\w+)(?: [^>]*)?\/>|<w:(pBdr|tabs)>[\s\S]*?<\/w:\2>/g)) {
      const name = m[1] ?? m[2];
      if (name === 'spacing') Object.assign(spacing, attrs(m[0]));
      else if (name === 'ind') Object.assign(ind, attrs(m[0]));
      else para.set(name, m[0]);
    }
    for (const m of p.rpr.slice(7, -8).matchAll(/<w:(\w+)(?: [^>]*)?\/>/g)) run.set(m[1], m[0]);
  }
  const el = (n: string, a: Record<string, string>) => (Object.keys(a).length ? `<w:${n}${Object.entries(a).map(([k, v]) => ` w:${k}="${v}"`).join('')}/>` : '');
  return { para: [...para], run: [...run], spacing, ind, paraProps: readParaProps(`<w:pPr>${[...para.values()].join('')}${el('spacing', spacing)}${el('ind', ind)}</w:pPr>`), runProps: readRunProps(`<w:rPr>${[...run.values()].join('')}</w:rPr>`) };
}

/** Which properties an element of a run's or a paragraph's stands for. */
const RUN_OF: Record<string, (keyof RunProps)[]> = {
  rFonts: ['font', 'csFont'], sz: ['size'], szCs: ['csSize'], b: ['bold'], bCs: ['csBold'], i: ['italic'], iCs: ['csItalic'], color: ['color'], highlight: ['highlight'], shd: ['shade'], u: ['underline', 'underColor'], bdr: ['frame'], strike: ['strike'], dstrike: ['dstrike'],
  vertAlign: ['raise'], spacing: ['spacing'], kern: ['kern'], caps: ['caps'], smallCaps: ['smallCaps'], position: ['position'], w: ['scale'], em: ['em'],
};
const PARA_OF: Record<string, (keyof ParaProps)[]> = { jc: ['jc'], bidi: ['bidi'], keepNext: ['keepNext'], keepLines: ['keepLines'], widowControl: ['widowControl'], contextualSpacing: ['contextual'], shd: ['shade'], pBdr: ['border'], tabs: ['tabList'], pageBreakBefore: ['pageBreakBefore'], snapToGrid: ['snap'], suppressLineNumbers: ['uncounted'], mirrorIndents: ['mirror'], kinsoku: ['kinsoku'], wordWrap: ['wholeWords'], overflowPunct: ['hangs'], autoSpaceDE: ['roomLatin'], autoSpaceDN: ['roomDigits'] };
const SPACING: Record<string, keyof ParaProps> = { before: 'before', after: 'after', beforeAutospacing: 'autoBefore', afterAutospacing: 'autoAfter', line: 'line', lineRule: 'line' };
const IND: Record<string, keyof ParaProps> = { left: 'indStart', start: 'indStart', right: 'indEnd', end: 'indEnd', firstLine: 'indFirst', hanging: 'indFirst' };

const SCAN = /<w:tbl>|<\/w:tbl>|<w:tr(?: [^>]*)?>|<w:tc(?: [^>]*)?>\s*(?:<w:tcPr\/>|<w:tcPr>[\s\S]*?<\/w:tcPr>)?|<\/?w:txbxContent>|<w:p(?: [^>]*)?\/>|<w:p(?: [^>]*)?>\s*(?:<w:pPr\/>|<w:pPr>[\s\S]*?<\/w:pPr>)?|<w:r(?: [^>]*)?>\s*(?:<w:rPr\/>|<w:rPr>[\s\S]*?<\/w:rPr>)?/g;

/** A part of the file with what its tables' styles say written where it holds. */
export function tableLooks(xml: string, stylesXml: string, styles: Styles): string {
  if (!xml.includes('<w:tbl>')) return xml;
  const lookOf = looksOf(stylesXml);
  // First how many cells each row has: the last row and the last column are drawn by their place.
  const tables: number[][] = [], open: (number[] | null)[] = [];
  for (const m of xml.matchAll(SCAN)) {
    const t = m[0], top = open[open.length - 1];
    if (t === '<w:tbl>') { const rows: number[] = []; tables.push(rows); open.push(rows); }
    else if (t === '</w:tbl>' || t === '</w:txbxContent>') open.pop();
    else if (t === '<w:txbxContent>') open.push(null);
    else if (top && /^<w:tr/.test(t)) top.push(0);
    else if (top?.length && /^<w:tc/.test(t)) top[top.length - 1] += +(t.match(/<w:gridSpan w:val="(\d+)"/)?.[1] ?? 1);
  }
  const stack: (Table | null)[] = [];
  let count = 0, style: string | undefined;
  return xml.replace(SCAN, (t: string, offset: number) => {
    const top = stack[stack.length - 1];
    if (t === '<w:tbl>') {
      const pr = xml.slice(offset, offset + 6000).match(/<w:tblPr>[\s\S]*?<\/w:tblPr>/)?.[0] ?? '', l = pr.match(/<w:tblLook [^>]*>/)?.[0] ?? '';
      const bits = parseInt(attr(l, 'val') ?? '04A0', 16), bit = (name: string, mask: number) => { const v = attr(l, name); return v === undefined ? !!(bits & mask) : !/^(?:0|false|off)$/.test(v); };
      stack.push({
        look: lookOf(pr.match(/<w:tblStyle w:val="([^"]+)"/)?.[1]), rows: tables[count++] ?? [], row: -1, col: 0, parts: [], cached: new Map(),
        on: { firstRow: bit('firstRow', 0x20), lastRow: bit('lastRow', 0x40), firstColumn: bit('firstColumn', 0x80), lastColumn: bit('lastColumn', 0x100), hBand: !bit('noHBand', 0x200), vBand: !bit('noVBand', 0x400) },
      });
      return t;
    }
    if (t === '</w:tbl>' || t === '</w:txbxContent>') { stack.pop(); return t; }
    if (t === '<w:txbxContent>') { stack.push(null); return t; }
    if (!top?.look) { return t; }
    if (/^<w:tr/.test(t)) { top.row++; top.col = 0; return t; }
    if (/^<w:tc/.test(t)) return cell(top, t);
    const set = top.parts.length ? top.cached.get(key(top.parts)) ?? remember(top) : undefined;
    if (/^<w:p[ >]/.test(t)) {
      if (t.endsWith('/>') && !t.includes('<w:pPr')) style = undefined;
      else style = t.match(/<w:pStyle w:val="([^"]+)"/)?.[1];
      return set ? paragraph(t, set, style, styles) : t;
    }
    return set ? run(t, set, style, styles) : t;
  });
}

const ids = new WeakMap<Part, number>();
let next = 0;
const key = (parts: Part[]) => parts.map((p) => ids.get(p) ?? (ids.set(p, ++next), next)).join();
const remember = (t: Table) => { const s = together(t.parts); t.cached.set(key(t.parts), s); return s; };

/** The parts of the style that reach a cell, the nearest last, and the cell with what they say of it. */
function cell(t: Table, xml: string): string {
  const span = +(xml.match(/<w:gridSpan w:val="(\d+)"/)?.[1] ?? 1), look = t.look!, col = t.col, last = t.rows[t.row] ?? 0, row = t.row;
  t.col += span;
  const { on: yes } = t, first = yes.firstRow && row === 0 && look.some.has('firstRow'), end = yes.lastRow && row === t.rows.length - 1 && look.some.has('lastRow') && row > 0;
  const left = yes.firstColumn && col === 0, right = yes.lastColumn && col + span >= last;
  const names: [string, boolean, boolean, boolean, boolean][] = [];
  // Whether a side of the cell is on the edge of the part it is in: the top, the bottom, the start, the end.
  const edges = [col === 0, col + span >= last] as const;
  if (yes.vBand && !left && !right) { const n = col - (yes.firstColumn ? 1 : 0), k = Math.floor(n / look.colBand); names.push([k % 2 ? 'band2Vert' : 'band1Vert', row === 0, row === t.rows.length - 1, n % look.colBand === 0, (n + span) % look.colBand === 0]); }
  if (yes.hBand && !(yes.firstRow && row === 0) && !(yes.lastRow && row === t.rows.length - 1 && row > 0)) { const n = row - (yes.firstRow ? 1 : 0), k = Math.floor(n / look.rowBand); names.push([k % 2 ? 'band2Horz' : 'band1Horz', n % look.rowBand === 0, (n + 1) % look.rowBand === 0, ...edges]); }
  if (left) names.push(['firstCol', row === 0, row === t.rows.length - 1, true, true]);
  if (right) names.push(['lastCol', row === 0, row === t.rows.length - 1, true, true]);
  if (first) names.push(['firstRow', true, true, ...edges]);
  if (end) names.push(['lastRow', true, true, ...edges]);
  if (first && left) names.push(['nwCell', true, true, true, true]);
  if (first && right) names.push(['neCell', true, true, true, true]);
  if (end && left) names.push(['swCell', true, true, true, true]);
  if (end && right) names.push(['seCell', true, true, true, true]);
  const some = names.flatMap(([n, ...at]) => (look.some.get(n) ?? []).map((part) => ({ part, at })));
  t.parts = [...look.all, ...some.map((x) => x.part)].filter((p) => p.ppr || p.rpr || p.tcpr);
  if (!some.some((x) => x.part.tcpr)) return xml;
  // A cell of a part has the part's color, and its lines on the sides that are the part's edges.
  const has = xml.match(/<w:tcPr>([\s\S]*)<\/w:tcPr>/)?.[1] ?? '', sides: Record<string, string> = {};
  let shade = '', valign = '';
  for (const { part, at } of some) {
    shade = part.tcpr.match(/<w:shd [^>]*>/)?.[0] ?? shade;
    valign = part.tcpr.match(/<w:vAlign [^>]*>/)?.[0] ?? valign;
    const b = part.tcpr.match(/<w:tcBorders>([\s\S]*?)<\/w:tcBorders>/)?.[1];
    const line = (re: string) => b?.match(new RegExp(`<w:(?:${re}) [^>]*>`))?.[0];
    for (const [i, side, outer, inner] of [[0, 'top', 'top', 'insideH'], [1, 'bottom', 'bottom', 'insideH'], [2, 'left', 'left|start', 'insideV'], [3, 'right', 'right|end', 'insideV']] as const) {
      const l = line(at[i] ? outer : inner);
      if (l) sides[side] = l.replace(/^<w:\w+/, `<w:${side}`);
    }
  }
  const own = has.match(/<w:tcBorders>([\s\S]*?)<\/w:tcBorders>/)?.[1] ?? '';
  for (const s of Object.keys(sides)) if (new RegExp(`<w:(?:${s === 'left' ? 'left|start' : s === 'right' ? 'right|end' : s}) `).test(own)) delete sides[s];
  const lines = Object.values(sides).join('');
  const inner = (lines ? has.replace(/<w:tcBorders>[\s\S]*?<\/w:tcBorders>/, '') + `<w:tcBorders>${own}${lines}</w:tcBorders>` : has) + (shade && !/<w:shd /.test(has) ? shade : '') + (valign && !/<w:vAlign /.test(has) ? valign : '');
  return `${xml.replace(/<w:tcPr>[\s\S]*<\/w:tcPr>|<w:tcPr\/>/, '')}<w:tcPr>${inner}</w:tcPr>`;
}

/** Attributes the paragraph and its styles leave out. */
const missing = (from: Record<string, string>, names: Record<string, keyof ParaProps>, own: ParaProps, styled: ParaProps) => Object.entries(from).filter(([k]) => names[k] && own[names[k]] === undefined && styled[names[k]] === undefined);

function paragraph(t: string, set: Set1, style: string | undefined, styles: Styles): string {
  const empty = t.endsWith('/>') && !t.includes('<w:pPr'), head = t.match(/^<w:p(?: [^>]*?)?(?=\/?>)/)![0];
  // What was there before a tracked change of it is not what it says.
  const body = t.match(/<w:pPr>([\s\S]*)<\/w:pPr>/)?.[1] ?? '', cut = body.search(/<w:pPrChange /), now = cut < 0 ? body : body.slice(0, cut), was = cut < 0 ? '' : body.slice(cut);
  const own = readParaProps(`<w:pPr>${now}</w:pPr>`), styled = styles.resolved(styles.paraId(style), false);
  let out = now;
  const put = (name: string, add: [string, string][]) => {
    if (!add.length) return;
    const xml = add.map(([k, v]) => ` w:${k}="${v}"`).join(''), at = new RegExp(`(<w:${name}(?: [^>]*?)?)(\\s*/>)`), before = out.replace(/<w:rPr>[\s\S]*<\/w:rPr>/, '');
    out = at.test(before) ? out.replace(at, `$1${xml}$2`) : `${out.match(/^\s*<w:pStyle [^>]*>/)?.[0] ?? ''}<w:${name}${xml}/>${out.replace(/^\s*<w:pStyle [^>]*>/, '')}`;
  };
  put('spacing', missing(set.spacing, SPACING, own, styled.para));
  put('ind', missing(set.ind, IND, own, styled.para));
  const add = set.para.filter(([n]) => PARA_OF[n]?.every((k) => own[k] === undefined && styled.para[k] === undefined)).map(([, x]) => x).join('');
  // Its mark, whose size an empty paragraph has.
  const mark = out.match(/<w:rPr>([\s\S]*)<\/w:rPr>/)?.[1], marked = runXml(mark ?? '', set, styled.run);
  if (marked !== (mark ?? '')) out = mark === undefined ? `${out}<w:rPr>${marked}</w:rPr>` : out.replace(/<w:rPr>[\s\S]*<\/w:rPr>/, () => `<w:rPr>${marked}</w:rPr>`);
  if (add) out = `${out.match(/^\s*<w:pStyle [^>]*>/)?.[0] ?? ''}${add}${out.replace(/^\s*<w:pStyle [^>]*>/, '')}`;
  if (out === now) return t;
  return `${head}><w:pPr>${out}${was}</w:pPr>${empty ? '</w:p>' : ''}`;
}

/** A run's properties with those the style of its table says and nothing nearer does. */
function runXml(body: string, set: Set1, ...nearer: RunProps[]): string {
  const cut = body.search(/<w:rPrChange /), now = cut < 0 ? body : body.slice(0, cut), was = cut < 0 ? '' : body.slice(cut);
  const own = readRunProps(`<w:rPr>${now}</w:rPr>`);
  const add = set.run.filter(([n]) => RUN_OF[n]?.every((k) => own[k] === undefined && nearer.every((x) => x[k] === undefined))).map(([, x]) => x).join('');
  return add ? now + add + was : body;
}

function run(t: string, set: Set1, style: string | undefined, styles: Styles): string {
  const body = t.match(/<w:rPr>([\s\S]*)<\/w:rPr>/)?.[1] ?? '', char = body.match(/<w:rStyle w:val="([^"]+)"/)?.[1];
  const out = runXml(body, set, styles.resolved(styles.paraId(style), false).run, ...(char ? [styles.resolved(char, false).run] : []));
  return out === body ? t : `${t.replace(/<w:rPr>[\s\S]*<\/w:rPr>|<w:rPr\/>/, '')}<w:rPr>${out}</w:rPr>`;
}
