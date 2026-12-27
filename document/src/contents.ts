// A table of contents and a list of figures: paragraphs of links,
// each with the page it leads to. What they are is told by their styles, which have Word's names.
import { styleOf } from './format';
import type { ParagraphStyle } from './styles';
import { targetText } from './fields';
import type { Block, Doc } from './model';

/** Word's names. Level 0: of figures, or of anything else with a caption. */
const NAME = /^(?:toc ([1-9])|(table of figures))$/i;
export const contentsStyle = (level: number) => (level ? `TOC ${level}` : 'Table of Figures');
/** The level of a line of contents; null: it is none. */
export function contentsLevel(b: Block, styles: ParagraphStyle[]): number | null {
  const m = b.note === undefined && b.endnote === undefined ? NAME.exec(styleOf(b, styles)?.name ?? '') : null;
  return m ? +(m[1] ?? 0) : null;
}

/** The block a line of contents leads to. */
export function leadsTo(doc: Doc, b: Block): Block | undefined {
  const id = b.runs?.map((r) => (r.ref && !r.ref.what ? r.ref.target : r.style.wrap?.find((w) => w.tag === 'a')?.attrs.find((a) => a.name === 'href')?.value.replace(/^#/, ''))).find(Boolean);
  return id === undefined ? undefined : doc.blocks.find((x) => x.anchors?.some((a) => a.id === id));
}

export interface Contents { from: number; to: number; /** Of the captions with this counter; missing: of the headings. */ of?: string; levels: number }
/** The contents a block is in: the lines around it, from index `from` until `to`. */
export function contentsAt(doc: Doc, i: number, styles: ParagraphStyle[]): Contents | null {
  const level = (k: number) => (doc.blocks[k] ? contentsLevel(doc.blocks[k], styles) : null), here = level(i);
  if (here === null) return null;
  const same = (k: number) => { const l = level(k); return l !== null && (l === 0) === (here === 0); };
  let from = i, to = i + 1;
  while (same(from - 1)) from--;
  while (same(to)) to++;
  if (here) return { from, to, levels: Math.max(3, ...doc.blocks.slice(from, to).map((_b, k) => level(from + k) ?? 0)) };
  let of: string | undefined;
  for (let k = from; k < to && !of; k++) of = leadsTo(doc, doc.blocks[k])?.runs?.find((r) => r.ref?.what === 'count')?.ref!.target;
  return of ? { from, to, of, levels: 0 } : null;
}

export interface ContentsEntry { block: number; level: number; text: string }
/** What a table of contents of the document has now. */
export function contentsOf(doc: Doc, of?: string, levels = 3): ContentsEntry[] {
  const out: ContentsEntry[] = [];
  for (const b of doc.blocks) {
    if (b.note !== undefined || b.endnote !== undefined) continue;
    const level = of === undefined ? +(/^h([1-6])$/.exec(b.type)?.[1] ?? 0) : 0;
    if (of === undefined ? !level || level > levels : !b.runs?.some((r) => r.ref?.what === 'count' && r.ref.target === of)) continue;
    const text = `${b.format?.marker && level ? `${b.format.marker} ` : ''}${targetText(doc, b.id)}`.trim();
    if (text) out.push({ block: b.id, level, text });
  }
  return out;
}

/** A counter's name for a label of captions: a letter first, and no sign CSS would read. */
export const counterName = (label: string): string => label.trim().replace(/\s+/g, '_').replace(/[^\p{L}\p{M}\p{N}_-]/gu, '').replace(/^(?=[\d-])/, '_') || 'Figure';
