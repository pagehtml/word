// The elements the format gives a part of their own by where they stand and what role they say:
// a footnote, an item of the list of endnotes, and the region of the review with its comments. Of the tree the
// parser made, and of the tree the reader walks: they say their attributes in two ways.
interface Any { tagName?: string; tag?: string; attrs?: readonly { name: string; value: string }[] | Record<string, string>; parentNode?: unknown; parent?: unknown }

const tagOf = (n: Any | null | undefined) => n?.tagName ?? n?.tag;
const said = (n: Any | null | undefined, name: string): string | undefined => (Array.isArray(n?.attrs) ? (n!.attrs as readonly { name: string; value: string }[]).find((a) => a.name === name)?.value : (n?.attrs as Record<string, string> | undefined)?.[name]);
const above = (n: Any | null | undefined): Any | undefined => ((n?.parentNode ?? n?.parent) as Any | null | undefined) ?? undefined;

/** On the one element that holds the comments of the reviewers. */
export const REVIEW = 'data-pagehtml-review';
/** `<section role="doc-endnotes">`: where endnotes stand, in a list. */
export const isEndnotes = (n: unknown): boolean => tagOf(n as Any) === 'section' && said(n as Any, 'role') === 'doc-endnotes';
/** The list in it: its items are notes, and to an editor it is no list. */
export const isEndList = (n: unknown): boolean => tagOf(n as Any) === 'ol' && isEndnotes(above(n as Any));
/** An endnote. */
export const isEndnote = (n: unknown): boolean => tagOf(n as Any) === 'li' && isEndList(above(n as Any));
export const isFootnote = (n: unknown): boolean => tagOf(n as Any) === 'aside' && said(n as Any, 'role') === 'doc-footnote';
export const isNoteElement = (n: unknown): boolean => isFootnote(n) || isEndnote(n);
export const isReviewRegion = (n: unknown): boolean => tagOf(n as Any) === 'section' && said(n as Any, REVIEW) !== undefined;
export const isComment = (n: unknown): boolean => tagOf(n as Any) === 'div' && said(n as Any, 'role') === 'comment';

/** What opens the endnotes in a file we write: the numbers are text, as a note's are, so the list has none of its own. */
export const ENDNOTES_OPEN = '<section role="doc-endnotes"><ol style="list-style-type: none; margin: 0; padding: 0">';
export const ENDNOTES_CLOSE = '</ol></section>';
