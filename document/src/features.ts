// The registry of the format (features.json): every element, attribute, property
// and value a file may have, one line each. The checker (check.ts) reads its lists from it, and
// A script writes the table of features from it. A property's values are
// written as CSS writes them, `none | <length [0,∞]>{1,2}`; what a type holds is a test that
// check.ts gives, by the type's name.
import data from './features.json';

export type Test = (v: string) => boolean;
export type Context = 'element' | 'marker' | 'page' | 'margin-box' | 'footnote' | 'font-face';
export type WordState = 'yes' | 'near' | 'no';
/** What is said of a thing that is ours, and of no standard. */
export interface Own { initial?: string; inherited?: boolean; on?: string; word: WordState; /** The closest in a standard, and why it is not that. */ near: string; /** What a reader without it shows. */ without?: string; }
export interface Property { name: string; module: string; values: Partial<Record<Context, string>>; own?: Own }
export interface ElementEntry { name: string; module: string; in: 'head' | 'body' | 'math' }
export interface Attribute { name: string; module: string; /** `*`: every element of the body, and `html`. */ on: '*' | string[]; values?: string; own?: Own }
export interface Features {
  format: string; edition: number; modules: Record<string, string>; types: Record<string, string>;
  /** The core alone: the words of its grammars that only a module brings, which module, and what its types come to without them. */
  core: { without: Record<string, string[]>; brought: Record<string, Record<string, string[]>>; types: Record<string, string> };
  properties: Property[]; shorthands: string[]; theme: { name: string; module: string }[];
  /** What is said on `:root` beside the theme. */
  root: { name: string; values: string; module: string; word: WordState }[];
  values: { name: string; in: string; module: string; word: WordState }[];
  elements: ElementEntry[]; attributes: Attribute[];
}
export const FEATURES = data as unknown as Features;

/** A test of a type: `within` is its range, when the grammar gives one. */
export type Types = Record<string, (v: string, within?: [number, number]) => boolean>;
const end = (s: string) => (s === '∞' ? Infinity : +s);
const TERM = /^<([a-z][a-z-]*)(?:\s+\[([^,\]]+),([^\]]+)\])?>(?:\{(\d+),(\d+)\})?$/;

/** The test a grammar stands for: words and types with `|` between them. Throws on what it cannot read, so a slip in the registry is heard at once. */
export function grammar(g: string, types: Types): Test {
  const words = new Set<string>(), tests: Test[] = [];
  for (const t of g.split(/\s+\|\s+/)) {
    const m = TERM.exec(t);
    if (!m) { if (!/^[a-z][a-z-]*$/.test(t)) throw new Error(`features.json: ${t} in ${g}`); words.add(t); continue; }
    if (!Object.hasOwn(types, m[1])) throw new Error(`features.json: no type <${m[1]}>`);
    const type = types[m[1]], within: [number, number] | undefined = m[2] === undefined ? undefined : [end(m[2]), end(m[3])], one: Test = (v) => type(v, within);
    tests.push(m[4] === undefined ? one : (v) => { const p = v.split(/\s+/); return p.length >= +m[4] && p.length <= +m[5] && p.every(one); });
  }
  return (v) => words.has(v) || tests.some((t) => t(v));
}

/** The properties of one place, each with its test. */
export const tableOf = (c: Context, types: Types): Record<string, Test> => Object.fromEntries(FEATURES.properties.flatMap((p) => (p.values[c] === undefined ? [] : [[p.name, grammar(p.values[c], types)]])));
/** The elements of the head or of the body, each with the attributes that are its own. */
export const elementsOf = (where: 'head' | 'body'): Record<string, string[]> => Object.fromEntries(FEATURES.elements.filter((e) => e.in === where).map((e) => [e.name, FEATURES.attributes.filter((a) => a.on !== '*' && a.on.includes(e.name)).map((a) => a.name)]));
/** The attributes every element may have. */
export const EVERYWHERE = FEATURES.attributes.filter((a) => a.on === '*').map((a) => a.name);
/** The elements an attribute is on. */
export const holdersOf = (attribute: string): ReadonlySet<string> => { const on = FEATURES.attributes.find((a) => a.name === attribute)?.on; if (!Array.isArray(on)) throw new Error(`features.json: ${attribute}`); return new Set(on); };
