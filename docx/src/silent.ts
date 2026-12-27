// What Word has in a file and this format has no place for, and that nothing else on the way in says: each is told once,
// with how many there are. What is not seen on the page is not told.
import { say, worded } from '../../document/src/words';
import type { Notice } from './inspect';
import type { Zip } from './zip';

/** An address that runs something, or a page inside the address. */
export const runs = (to: string) => /^(?:javascript|vbscript|data):/i.test(to.replace(/&(?:#x?[0-9a-f]+|\w+);/gi, (e) => (/^&#x?/i.test(e) ? String.fromCodePoint(Math.min(0x10ffff, parseInt(e.replace(/^&#x?/i, ''), /^&#x/i.test(e) ? 16 : 10) || 0x20)) : e)).replace(/[\u0000-\u0020\u007f-\u009f\u00ad\u200b-\u200f\ufeff]/g, ''));
const ON = '(?:\\s*/>| w:val="(?:1|true|on)"\\s*/>)';
const PLAIN = 'clear|nil|solid';

/** One thing: what finds it, and what is said of `n` of them. */
const THINGS = worded((): [find: RegExp, level: Notice['level'], says: (n: number) => string][] => [
  [/<w:(?:dir|bdo)[ >]/g, 'changed', (n) => say('import.directions', { count: n })],
  [/<w:altChunk[ >]/g, 'lost', (n) => say('import.separate-parts', { count: n })],
  [/<w:fitText /g, 'changed', (n) => say('import.fit-text', { count: n })],
  [new RegExp(`<w:(?:noWrap|tcFitText)${ON}`, 'g'), 'changed', (n) => say('import.no-wrap', { count: n })],
  [new RegExp(`<w:shd (?![^>]*w:val="(?:${PLAIN})")[^>]*>`, 'g'), 'changed', (n) => say('import.patterns', { count: n })],
  [/<w:(?:tl2br|tr2bl) (?![^>]*w:val="(?:nil|none)")[^>]*>/g, 'changed', (n) => say('import.diagonal-lines', { count: n })],
  [/<w:textAlignment w:val="(?:top|center|bottom)"/g, 'changed', (n) => say('import.text-alignment', { count: n })],
  [/<w:bar (?![^>]*w:val="(?:nil|none)")[^>]*>/g, 'changed', (n) => say('import.side-lines', { count: n })],
  [/<w:between (?![^>]*w:val="(?:nil|none)")[^>]*>/g, 'changed', (n) => say('import.lines-between', { count: n })],
  [/<w:ptab /g, 'changed', (n) => say('import.fixed-tabs', { count: n })],
  [/<w:effect w:val="(?!none")/g, 'changed', (n) => say('import.animation', { count: n })],
  [new RegExp(`<w:br (?=[^>]*w:clear="(?:left|right|all)")(?![^>]*w:type="(?:page|column)")[^>]*>`, 'g'), 'changed', (n) => say('import.line-clear', { count: n })],
  [/<w:(?:top|left|start|bottom|right|end|bdr) (?=[^>]*w:(?:shadow|frame)="(?:1|true|on)")(?![^>]*w:val="(?:nil|none)")[^>]*>/g, 'changed', (n) => say('import.line-effects', { count: n })],
  [/<w:eastAsianLayout (?=[^>]*w:(?:combine|vert)="(?:1|true|on)")[^>]*>/g, 'changed', (n) => say('import.two-in-one', { count: n })],
  [/<w:numFmt (?=[^>]*w:format="[^"])[^>]*>/g, 'changed', (n) => say('import.number-pattern', { count: n })],
  [/<w:(?:day|month|year)(?:Short|Long)\s*\/>/g, 'lost', (n) => say('import.old-dates', { count: n })],
  [/<(?:wp:docPr|pic:cNvPr|wps:cNvPr) (?=[^>]*\bhidden="(?:1|true)")[^>]*>/g, 'changed', (n) => say('import.hidden-drawings', { count: n })],
  [/<a:ln (?=[^>]*\bcmpd="(?!sng)\w)[^>]*>(?!\s*<a:noFill)/g, 'changed', (n) => say('import.double-lines', { count: n })],
  [/<a:tile[ />]/g, 'changed', (n) => say('import.tiles', { count: n })],
  [/<wps:spPr(?: [^>]*)?>(?:(?!<\/wps:spPr>|<a:ln[ >])[\s\S])*<a:gradFill/g, 'changed', (n) => say('import.gradients', { count: n })],
  [/<wps:spPr(?: [^>]*)?>(?:(?!<\/wps:spPr>)[\s\S])*<a:(?:scene3d|sp3d|effectLst)(?: [^>]*)?>(?!<\/)/g, 'changed', (n) => say('import.shape-effects', { count: n })],
]);
/** Of the properties of a row: what is told of the row, and not of its table. */
const ROWS = worded((): ReturnType<typeof THINGS> => [
  [/<w:jc w:val="(?:center|right|end)"/, 'changed', (n) => say('import.row-place', { count: n })],
  [/<w:tblCellSpacing /, 'changed', (n) => say('import.row-spacing', { count: n })],
  [new RegExp(`<w:hidden${ON}`), 'changed', (n) => say('import.row-hidden', { count: n })],
]);

/** How many levels of the lists the text is in stand their number at the end or in the middle of its place (`lvlJc`). */
function numbersMoved(zip: Zip, xml: string): number {
  const lists = zip.text('word/numbering.xml'); if (!lists) return 0;
  const of = new Map([...lists.matchAll(/<w:num [^>]*w:numId="(\d+)"[^>]*>[\s\S]*?<w:abstractNumId w:val="(\d+)"/g)].map((m) => [m[1], m[2]]));
  const used = new Set([...xml.matchAll(/<w:numPr>([\s\S]*?)<\/w:numPr>/g)].flatMap((m) => { const a = of.get(/<w:numId w:val="(\d+)"/.exec(m[1])?.[1] ?? ''); return a ? [`${a} ${/<w:ilvl w:val="(\d+)"/.exec(m[1])?.[1] ?? 0}`] : []; }));
  let n = 0;
  for (const a of lists.matchAll(/<w:abstractNum [^>]*w:abstractNumId="(\d+)"[^>]*>([\s\S]*?)<\/w:abstractNum>/g))
    for (const l of a[2].matchAll(/<w:lvl [^>]*w:ilvl="(\d+)"[^>]*>([\s\S]*?)<\/w:lvl>/g)) if (used.has(`${a[1]} ${l[1]}`) && /<w:lvlJc w:val="(?:right|end|center)"/.test(l[2]) && !/<w:numFmt w:val="none"/.test(l[2])) n++;
  return n;
}

/** What a file has of these, in its text, its notes and its running heads. */
export function silentIn(zip: Zip, links: string): Notice[] {
  const out: Notice[] = [];
  // A look that was, in a tracked change, is no part of the file now; and of a drawing written twice, the newer is read.
  const xml = zip.names.filter((n) => /^word\/(?:document|footnotes|endnotes|header\d*|footer\d*)\.xml$/.test(n)).map((n) => (zip.text(n) ?? '').replace(/<w:(\w+Change) [\s\S]*?<\/w:\1>/g, '').replace(/<mc:Fallback>[\s\S]*?<\/mc:Fallback>/g, '')).join('\n');
  for (const [find, level, says] of THINGS()) { const n = (xml.match(find) ?? []).length; if (n) out.push({ level, text: says(n) }); }
  const moved = numbersMoved(zip, xml);
  if (moved) out.push({ level: 'changed', text: say('import.number-aligned', { count: moved }) });
  // The table a row is in: its own place says nothing where the table has the same.
  const tables = [...xml.matchAll(/<w:tblPr>((?:(?!<\/w:tblPr>)[\s\S])*)<\/w:tblPr>|<w:trPr>((?:(?!<\/w:trPr>)[\s\S])*)<\/w:trPr>/g)], found = ROWS().map(() => 0);
  let table = '';
  for (const m of tables) { if (m[1] !== undefined) { table = m[1]; continue; } ROWS().forEach(([find], i) => { const x = find.exec(m[2]); if (x && !table.includes(x[0])) found[i]++; }); }
  ROWS().forEach(([, level, says], i) => { if (found[i]) out.push({ level, text: says(found[i]) }); });
  const bad = [...links.matchAll(/<Relationship\b[^>]*\bTarget="([^"]*)"/g)].filter((m) => /\/hyperlink"/.test(m[0]) && runs(m[1])).length;
  if (bad) out.push({ level: 'lost', text: say('import.code-links', { count: bad }) });
  if (zip.names.some((n) => /vbaProject\.bin$/.test(n))) out.push({ level: 'lost', text: say('import.macros') });
  return out;
}
