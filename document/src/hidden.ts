// Hidden text: `display: none` around text, or on a paragraph. It is in the file and
// on no page. A document read with it shown (ReadOptions.hidden) has it as text, that says it is hidden.
import { withWrap, type Block, type Doc, type InlineStyle, type Wrap } from './model';
import { isReview } from './review';

const mine = (w: Wrap) => w.tag === 'span' && w.attrs.length === 1 && w.attrs[0].name === 'style' && /^\s*display\s*:\s*none\s*;?\s*$/.test(w.attrs[0].value);
/** The text of a run with this style is hidden, whatever its paragraph is. */
export const hiddenText = (s: InlineStyle | undefined): boolean => !!s?.wrap?.some((w) => w.hidden || mine(w));
/** The document shows what it hides. */
export const showsHidden = (doc: Doc): boolean => !!(doc.blocks.find((b) => b.source)?.source?.tree.look?.cascade.showing);

/** Text hidden, or no longer. What hides it by a class it had goes with the class. */
export function withHidden(doc: Doc, s: InlineStyle, on: boolean): InlineStyle {
  if (hiddenText(s) === on) return s;
  const wraps = s.wrap ?? [];
  if (!on) return doc.style(withWrap({ ...s }, wraps.filter((w) => !w.hidden && !mine(w))));
  // Inside what reviewers said of it, and around the rest.
  const at = wraps.filter(isReview).length;
  return doc.style(withWrap({ ...s }, [...wraps.slice(0, at), { tag: 'span', attrs: [{ name: 'style', value: 'display: none' }], hidden: true }, ...wraps.slice(at)]));
}

/** None of the paragraph is seen where hidden text is not shown: it is no block there. */
export const unseen = (b: Block): boolean => !!b.format?.hidden || (!!b.text && !!b.runs?.length && b.runs.every((r) => r.end <= r.start || hiddenText(r.style)));
/** How much of a paragraph up to an offset is seen where hidden text is not shown, and back. */
export const seenUpTo = (b: Block, offset: number): number => (b.format?.hidden ? 0 : (b.runs ?? []).reduce((n, r) => n - (hiddenText(r.style) ? Math.max(0, Math.min(offset, r.end) - r.start) : 0), offset));
export function placeOfSeen(b: Block, seen: number): number {
  let at = seen;
  for (const r of b.runs ?? []) if (hiddenText(r.style) && r.start < at) at += r.end - r.start;
  return Math.min(at, b.text.length);
}
