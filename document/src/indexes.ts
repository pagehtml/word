// The index of a book: places marked in the text, and paragraphs that
// list them, each with links to the pages they are on. The paragraphs' styles have Word's names.
import { BOOK_GROUPS, comparePlaces, placeInBooks, type BookOf } from './books';
import { styleOf } from './format';
import { marksOf } from './marks';
import type { Block, Doc } from './model';
import type { DocStyle, ParagraphStyle } from './styles';

const NAME = /^index (?:([1-9])|(heading))$/i;
export const indexStyle = (level: number) => (level ? `Index ${level}` : 'Index Heading');
/** The level of a line of an index, 0 for a letter over it; null: it is none. */
export function indexLevel(b: Block, styles: ParagraphStyle[]): number | null {
  const m = b.note === undefined && b.endnote === undefined ? NAME.exec(styleOf(b, styles)?.name ?? '') : null;
  return m ? +(m[1] ?? 0) : null;
}
export interface IndexAt { from: number; to: number; /** It has letters over its lines. */ letters: boolean; /** Its pages stand at the end of the line. */ tabs: boolean }
/** The index a block is in: the lines around it, from index `from` until `to`. */
export function indexAt(doc: Doc, i: number, styles: ParagraphStyle[]): IndexAt | null {
  const level = (k: number) => (doc.blocks[k] ? indexLevel(doc.blocks[k], styles) : null);
  if (level(i) === null) return null;
  let from = i, to = i + 1;
  while (level(from - 1) !== null) from--;
  while (level(to) !== null) to++;
  const lines = doc.blocks.slice(from, to);
  return { from, to, letters: lines.some((_b, k) => level(from + k) === 0), tabs: lines.some((b) => b.text.includes('\t')) };
}

/** `a:b` is b under a; `\:` is a colon. */
export const indexPath = (v: string): string[] => (v.match(/(?:\\.|[^:\\]|\\$)+/gs) ?? []).map((s) => s.replace(/\\(.)/gs, '$1').replace(/\s+/g, ' ').trim()).filter(Boolean).slice(0, 9);
export const indexValue = (path: string[]): string => path.map((s) => s.trim().replace(/[\\:]/g, '\\$&')).filter(Boolean).join(':');

export interface IndexLine { level: number; text: string; places: { block: number; offset: number }[]; /** In place of pages, or after them: where to look. */ see: string[] }
/** The order of an index: of the letters, or of the books, their chapters and verses, or their leaves. */
export type IndexOrder = 'letters' | 'books';
/** The style of the first level says it, for every index of the document. */
export const indexOrder = (styles: DocStyle[]): IndexOrder => (styles.some((s) => /^index 1$/i.test(s.name) && s.css['--pagehtml-index-order'] === 'books') ? 'books' : 'letters');
/**
 * What an index of the document has now, in its order. `letters`: with each letter over what begins with it.
 * In the order of the books what is no place of a book stands after them, by its letters.
 */
export function indexOf(doc: Doc, lang = 'he', letters = false, order: IndexOrder = 'letters'): IndexLine[] {
  interface Node { text: string; places: IndexLine['places']; see: string[]; kids: Map<string, Node> }
  const root: Node = { text: '', places: [], see: [], kids: new Map() };
  for (const p of marksOf(doc, 'index')) {
    let at = root;
    for (const text of indexPath(p.mark.value)) { let k = at.kids.get(text); if (!k) at.kids.set(text, (k = { text, places: [], see: [], kids: new Map() })); at = k; }
    if (at === root) continue;
    if (p.mark.more) { if (!at.see.includes(p.mark.more)) at.see.push(p.mark.more); } else at.places.push({ block: p.block, offset: p.start });
  }
  const by = new Intl.Collator(lang, { numeric: true, sensitivity: 'base', ignorePunctuation: true }), out: IndexLine[] = [];
  const walk = (n: Node, level: number, of?: BookOf) => {
    let last = '';
    const kids = [...n.kids.values()].map((k) => ({ k, place: order === 'books' ? placeInBooks(k.text, of) : null }));
    kids.sort((a, b) => (a.place && b.place ? comparePlaces(a.place, b.place) : +!a.place - +!b.place) || by.compare(a.k.text, b.k.text) || (a.k.text < b.k.text ? -1 : 1));
    for (const { k, place } of kids) {
      const first = place ? BOOK_GROUPS[place.of.group] : /[\p{L}\p{N}]/u.exec(k.text.normalize('NFD'))?.[0].toLocaleUpperCase(lang) ?? '';
      if (letters && level === 1 && first !== last) { out.push({ level: 0, text: first, places: [], see: [] }); last = first; }
      out.push({ level, text: k.text, places: k.places, see: k.see });
      walk(k, level + 1, place?.of);
    }
  };
  walk(root, 1);
  return out;
}
