import type { Block } from './model';

/**
 * What opens the paragraph `next` from a box beside its first lines: a large letter,
 * or a word ("חלון" of a printed book). `inside`: what the box holds. No mark in the file says
 * it: a word is one when it stands higher than a line and a half of the text beside it.
 */
export function openingOf(inside: readonly Block[], next: Block | undefined): 'letter' | 'word' | undefined {
  if (inside.length !== 1) return undefined;
  const text = inside[0].text.trim(), letters = [...text].filter((c) => !/\p{M}/u.test(c)).length;
  if (!letters) return undefined;
  if (letters <= 2) return 'letter';
  const line = next?.format?.lineHeight ?? 0;
  return letters <= 40 && text.split(/\s+/).length <= 3 && line > 0 && (inside[0].format?.lineHeight ?? 0) >= line * 1.5 ? 'word' : undefined;
}
