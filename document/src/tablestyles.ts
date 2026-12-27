// Styles of tables: a class on `table` and rules for its cells by their
// place: the head, the bands, the first and the last column, the last row. The colors are the
// theme's, by name. Word's own names go with them, so that a file that goes there has its styles.
import { parseDeclarations, parseSelector, topRules } from './css';
import { unquote } from './cssstring';

/** Which parts of a style a table shows: classes of the table beside the style's own. Its head is `thead`. */
export const TABLE_PARTS = ['bands', 'col-bands', 'first-col', 'last-col', 'last-row'] as const;
export type TablePart = (typeof TABLE_PARTS)[number];

export interface TableStyle { className: string; name: string }
/** What a look of a part says: of the cells, and of the text in them. */
export interface PartLook { cell?: Record<string, string>; text?: Record<string, string> }
export type StyleLook = Partial<Record<'all' | 'head' | TablePart, PartLook>> & { /** Of the table itself: the lines around it. */ table?: Record<string, string> };
type Place = 'all' | 'head' | TablePart;

/** The part's cells, as a selector. The later of two that reach a cell has the last word. */
const AT: Record<Place, (c: string) => string> = {
  all: (c) => `.${c} > * > tr > *`,
  'col-bands': (c) => `.${c}.col-bands > tbody > tr > :nth-child(odd)`,
  bands: (c) => `.${c}.bands > tbody > tr:nth-child(odd) > *`,
  'first-col': (c) => `.${c}.first-col > tbody > tr > :first-child`,
  'last-col': (c) => `.${c}.last-col > tbody > tr > :last-child`,
  'last-row': (c) => `.${c}.last-row > tbody > tr:last-child > *`,
  head: (c) => `.${c} > thead > tr > *`,
};
const ORDER = ['all', 'col-bands', 'bands', 'first-col', 'last-col', 'last-row', 'head'] as const;
const write = (d: Record<string, string>) => Object.entries(d).map(([k, v]) => `${k}: ${v};`).join(' ');
const quoted = (t: string) => `"${t.replace(/["\\<>{};\n\r]/g, '')}"`;

/** The rules of a table style. */
export function tableStyleCss(className: string, name: string, look: StyleLook): string {
  const out = [`.${className} { --pagehtml-style-name: ${quoted(name)}; --pagehtml-style-for: table; border-collapse: collapse;${look.table && Object.keys(look.table).length ? ` ${write(look.table)}` : ''} }`];
  for (const part of ORDER) {
    const l = look[part];
    if (l?.cell && Object.keys(l.cell).length) out.push(`${AT[part](className)} { ${write(l.cell)} }`);
    if (l?.text && Object.keys(l.text).length) out.push(`${AT[part](className)}, ${AT[part](className)} > p { ${write(l.text)} }`);
  }
  return out.join('\n');
}

/** The table styles a stylesheet has, in its order. */
export function tableStylesOf(css: readonly string[]): TableStyle[] {
  const out: TableStyle[] = [];
  for (const text of css) for (const r of topRules(text)) {
    const s = r.prelude.startsWith('@') ? null : parseSelector(r.prelude), c = s?.parts.length === 1 ? s.parts[0].compound : undefined;
    if (c?.classes.length !== 1) continue;
    const d = parseDeclarations(text.slice(r.open + 1, r.close)), get = (p: string) => d.find((x) => x.property === p)?.value;
    if (unquote(get('--pagehtml-style-for') ?? '') === 'table' && !out.some((x) => x.className === c.classes[0])) out.push({ className: c.classes[0], name: unquote(get('--pagehtml-style-name') ?? c.classes[0]) });
  }
  return out;
}

/** What a table style of the document says of each part. */
export function tableStyleLook(css: readonly string[], className: string): StyleLook {
  const out: StyleLook = {}, at = new Map(ORDER.flatMap((p) => [[AT[p](className), [p, 'cell']], [`${AT[p](className)}, ${AT[p](className)} > p`, [p, 'text']]] as [string, [Place, 'cell' | 'text']][]));
  for (const text of css) for (const r of topRules(text)) {
    const said = r.prelude.trim().replace(/\s+/g, ' '), hit = at.get(said);
    if (said === `.${className}`) {
      const table = Object.fromEntries(parseDeclarations(text.slice(r.open + 1, r.close)).filter((d) => d.property.startsWith('border') && d.property !== 'border-collapse').map((d) => [d.property, d.value]));
      if (Object.keys(table).length) out.table = table;
    }
    if (hit) (out[hit[0]] ??= {})[hit[1]] = Object.fromEntries(parseDeclarations(text.slice(r.open + 1, r.close)).map((d) => [d.property, d.value]));
  }
  return out;
}
