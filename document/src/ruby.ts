// What is read above the text (`ruby`): a word, or a letter of Chinese or Japanese, with its
// reading over it, in half its size. The reading is no part of the text: it stands on the element around it.
import { withWrap, type Block, type Doc, type InlineStyle, type Wrap } from './model';
import { isReview } from './review';

/** The reading a run is under. */
export const readingOf = (s: InlineStyle | undefined): Wrap['reading'] => s?.wrap?.find((w) => w.reading)?.reading;
const same = (a: Wrap['reading'], b: Wrap['reading']) => a?.text === b?.text && a?.nth === b?.nth;

/** The stretches of a paragraph with a reading over them. */
export function readingsIn(b: Block): { start: number; end: number; text: string; style: InlineStyle }[] {
  const out: { start: number; end: number; text: string; style: InlineStyle; of: Wrap['reading'] }[] = [];
  for (const r of b.runs ?? []) {
    const of = r.end > r.start && !r.image ? readingOf(r.style) : undefined, last = out[out.length - 1];
    if (!of) continue;
    if (last && last.end === r.start && same(last.of, of)) last.end = r.end;
    else out.push({ start: r.start, end: r.end, text: of.text, style: r.style, of });
  }
  return out;
}

/** `text` read above this run, or nothing. `before`: what stands before the text that gets it, which may say the same. */
export function withReading(doc: Doc, s: InlineStyle, text: string | null, before?: InlineStyle): InlineStyle {
  const wraps = (s.wrap ?? []).filter((w) => !w.reading), at = wraps.filter(isReview).length, was = readingOf(before);
  if (!text) return readingOf(s) ? doc.style(withWrap({ ...s }, wraps)) : s;
  return doc.style(withWrap({ ...s }, [...wraps.slice(0, at), { tag: 'ruby', attrs: [], reading: { text, ...(was?.text === text && !was.nth ? { nth: 1 as const } : {}) } }, ...wraps.slice(at)]));
}
