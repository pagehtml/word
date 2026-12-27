// The words the editor itself writes in a document, and the language it writes them in. They are of the
// document and not of the interface (words.ts): a file keeps them, whatever language the window is in when it is opened.
import type { HtmlNode } from './html';
import type { Doc } from './model';
import { mainTree } from './serialize';
import { directionIn } from './direction';

export interface ContentWords {
  /** The names of the styles a document begins with: they are written in the file once it has a style of its own. */
  normal: string; heading(level: number | string): string;
  /** The styles the first note and the first caption make. */
  footnote: string; endnote: string; caption: string;
  /** What a caption is called. */
  figure: string; table: string;
  /** What a field says until it is filled, and one that is a list. */
  hint: string; pick: string;
}
const HE: ContentWords = { normal: 'רגיל', heading: (n) => `כותרת ${n}`, footnote: 'טקסט הערת שוליים', endnote: 'טקסט הערת סיום', caption: 'כיתוב', figure: 'איור', table: 'טבלה', hint: 'להקליד כאן', pick: 'לבחור מהרשימה' };
const EN: ContentWords = { normal: 'Normal', heading: (n) => `Heading ${n}`, footnote: 'Footnote text', endnote: 'Endnote text', caption: 'Caption', figure: 'Figure', table: 'Table', hint: 'Type here', pick: 'Choose from the list' };

/** The words of a language. Hebrew when none is said, as every file was before there were others; English for one we have no words in. */
export const contentWords = (lang: string | undefined): ContentWords => (!lang || /^(he|iw)\b/i.test(lang) ? HE : EN);

/** Whether a language is written from the right. */
export function fromRight(lang: string): boolean {
  try { return /^(Hebr|Arab|Syrc|Thaa|Nkoo|Adlm)$/.test(new Intl.Locale(lang).maximize().script ?? ''); } catch { return false; }
}
/** This language, or, where the text runs the other way than it does, the one text of that direction is taken to be in. */
const suited = (lang: string, dir: 'rtl' | 'ltr') => (fromRight(lang) === (dir === 'rtl') ? lang : dir === 'rtl' ? 'he' : 'en');

const known = new WeakMap<Doc, string>();
/**
 * The language of a document: what its `html` says. One that says no direction there (a file from Word is said to be in
 * Hebrew, whatever it holds) is by the direction of most of its paragraphs, as it was opened.
 */
export function languageOf(doc: Doc): string {
  const has = known.get(doc);
  if (has) return has;
  const root = (mainTree(doc)?.root as HtmlNode | undefined)?.childNodes?.find((n) => n.nodeName === 'html') as HtmlNode | undefined;
  if (!root) return 'he';
  const said = (name: string) => root.attrs?.find((a) => a.name === name)?.value.trim();
  let lang = said('lang') || 'he';
  if (!said('dir')) { const right = doc.blocks.filter((b) => b.dir === 'rtl').length; if (right * 2 !== doc.blocks.length) lang = suited(lang, right * 2 > doc.blocks.length ? 'rtl' : 'ltr'); }
  known.set(doc, lang);
  return lang;
}

/** The language of the text at a place: what is said of these very letters, or their paragraph's, when it runs as that language does. */
export function languageAt(doc: Doc, block: number, offset: number): string {
  const b = doc.get(block), base = b.format?.base.lang || languageOf(doc), run = b.runs?.find((r) => r.end >= offset)?.style.lang;
  return run && run !== base ? run : suited(base, b.dir);
}

/** The text of a new file in another language: its `html` says so, and the way it runs. */
export const inLanguage = (html: string, lang: string): string => html.replace(/<html lang="[^"]*" dir="[^"]*">/, `<html lang="${lang}" dir="${directionIn(lang)}">`);
