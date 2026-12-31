// What the converter says of a file, in English alone. It stands in the package in place of words.ts of packages/document,
// which has every text of the app in each of its languages.
import en from './words/en.json';

export type Said = keyof typeof en;
type Text = string | { [kind: string]: string };

const kinds = new Intl.PluralRules('en');
export const language = (): string => 'en';
export const number = (n: number): string => n.toLocaleString('en');
export const moment = (t: string | number): string => { const d = new Date(t); return t && !Number.isNaN(+d) ? d.toLocaleString('en', { dateStyle: 'short', timeStyle: 'short' }) : ''; };

/** `put`: what goes in the `{places}` of the text; `count` is the number that its form is chosen by. */
export function say(key: Said, put: Record<string, unknown> = {}): string {
  const text = (en as Record<string, Text>)[key], count = put.count;
  const form = typeof text === 'string' ? text : (typeof count === 'number' ? text[kinds.select(count)] : undefined) ?? text.other;
  return form.replace(/\{(\w+)\}/g, (_, k: string) => (typeof put[k] === 'number' && k === 'count' ? number(put[k]) : String(put[k])));
}

/** What stands for what, such as a font and the one it was replaced with, as a list. Plain text, for a terminal too: no marks around the names. */
export const instead = (pairs: readonly (readonly [was: string, is: string])[]): string => pairs.map(([was, is]) => `${was} → ${is}`).join(', ');

/** Something made of texts, once. */
export function worded<T>(make: () => T): () => T {
  let made: { value: T } | undefined;
  return () => (made ??= { value: make() }).value;
}
