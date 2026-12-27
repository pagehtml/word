// Places in Tanakh and in the Talmud, as a book writes them ("בראשית א, ג", "ב״ק לא ע״ב"), for an index in
// the order of the books (`--pagehtml-index-order`).

const TANAKH = 'בראשית|שמות|ויקרא|במדבר|דברים|יהושע|שופטים|שמואל א,שמואל,שמ"א|שמואל ב,שמ"ב|מלכים א,מלכים,מל"א|מלכים ב,מל"ב|ישעיהו,ישעיה|ירמיהו,ירמיה|יחזקאל|הושע|יואל|עמוס|עובדיה|יונה|מיכה|נחום|חבקוק|צפניה|חגי|זכריה|מלאכי|תהלים,תהילים|משלי|איוב|שיר השירים,שה"ש|רות|איכה|קהלת|אסתר|דניאל|עזרא|נחמיה|דברי הימים א,דברי הימים,דה"א|דברי הימים ב,דה"ב';
/** In the order of the Mishnah. `*`: the Babylonian Talmud has it. */
const SHAS = '*ברכות|פאה|דמאי|כלאים|שביעית|תרומות|מעשרות|מעשר שני|חלה|ערלה|ביכורים,בכורים|*שבת|*עירובין,ערובין|*פסחים|*שקלים|*יומא|*סוכה|*ביצה|*ראש השנה,ר"ה|*תענית|*מגילה|*מועד קטן,מו"ק|*חגיגה|*יבמות|*כתובות|*נדרים|*נזיר|*סוטה|*גיטין|*קידושין,קדושין|*בבא קמא,ב"ק|*בבא מציעא,ב"מ|*בבא בתרא,ב"ב|*סנהדרין|*מכות|*שבועות|עדויות,עדיות|*עבודה זרה,ע"ז|אבות|*הוריות|*זבחים|*מנחות|*חולין|*בכורות|*ערכין|*תמורה|*כריתות|*מעילה|*תמיד|מידות,מדות|קינים|כלים|אהלות,אוהלות|נגעים|פרה|טהרות|מקואות,מקוואות|*נדה,נידה|מכשירין|זבים|טבול יום|ידים,ידיים|עוקצין,עוקצים';
/** The groups of an index, in their order. */
export const BOOK_GROUPS = ['תנ״ך', 'משנה', 'תלמוד בבלי', 'תלמוד ירושלמי', 'תוספתא'] as const;
const OF: Record<string, number> = { משנה: 1, בבלי: 2, ירושלמי: 3, תוספתא: 4 };

interface Named { book: number; bavli: boolean }
const names = (list: string) => new Map(list.split('|').flatMap((b, book) => b.replace('*', '').split(',').map((n): [string, Named] => [n, { book, bavli: b[0] === '*' }])));
const tanakh = names(TANAKH), shas = names(SHAS);

/** Letters alone, with one kind of quotes, and no points. */
const plain = (t: string) => t.normalize('NFKD').replace(/\p{M}/gu, '').replace(/[״“”„]|''/g, '"').replace(/[׳‘’´`]/g, "'").replace(/[,;()[\]]/g, ' ').replace(/\s+/g, ' ').trim();
const bare = (w: string) => w.replace(/["'״׳]/g, '');
const WORTH: Record<string, number> = Object.fromEntries([...'אבגדהוזחטיכלמנסעפצקרשת'].map((c, i) => [c, i < 9 ? i + 1 : i < 18 ? (i - 8) * 10 : (i - 17) * 100]));
/** A number in digits or in Hebrew letters; NaN: neither. */
export function numberOfLetters(word: string): number {
  const w = bare(word).replace(/[ךםןףץ]/g, (c) => ({ ך: 'כ', ם: 'מ', ן: 'נ', ף: 'פ', ץ: 'צ' })[c]!);
  if (/^\d{1,4}$/.test(w)) return +w;
  return w && /^ת*[קרש]?(?:ט[וז]|[יכלמנסעפצ]?[א-ט]?)$/.test(w) ? [...w].reduce((n, c) => n + WORTH[c], 0) : NaN;
}

/** The book a place is of. */
export interface BookOf { group: number; book: number }
/**
 * Where a place stands among the books: its group, its book, and its numbers. `of`: the book it is in, where
 * the text says only the rest. Null: it is no such place.
 */
export function placeInBooks(text: string, of?: BookOf): { of: BookOf; at: number[] } | null {
  let words = plain(text).split(' ').filter(Boolean), said: number | undefined;
  if (!of) {
    if (words.length > 1 && bare(words[0]) in OF) { said = OF[bare(words[0])]; words = words.slice(1); }
    if (words.length > 1 && /^(מסכת|ספר)$/.test(words[0])) words = words.slice(1);
    for (let n = Math.min(3, words.length); n > 0 && !of; n--) {
      const has = words.slice(0, n), key = [has.join(' '), has.map(bare).join(' ')];
      const t = said === undefined ? tanakh.get(key[0]) ?? tanakh.get(key[1]) : undefined, s = t ? undefined : shas.get(key[0]) ?? shas.get(key[1]);
      if (t) of = { group: 0, book: t.book }; else if (s) of = { group: said ?? (s.bavli ? 2 : 1), book: s.book };
      if (of) words = words.slice(n);
    }
    if (!of) return null;
  }
  const at: number[] = [], leaf = of.group === 2;
  for (const w of words.join(' ').split(/[ :]+(?=\S)/)) {
    if (/^(פרק|פסוק|דף|עמוד|משנה|הלכה)$/.test(w) || !w) continue;
    const [, first, end] = /^(.*?)(?:[-–־].*)?([.:]?)$/.exec(w)!, side = leaf && at.length === 1 ? /^ע?"?([אב])$/.exec(first.replace(/'/g, '')) : null, n = side ? (side[1] === 'א' ? 1 : 2) : numberOfLetters(first);
    // Words after the numbers say nothing of the place; in place of them, this is no place of the book.
    if (Number.isNaN(n)) { if (at.length) break; return null; }
    at.push(n);
    // A stop after the leaf is its first side, and two are the other.
    if (leaf && at.length === 1 && end) at.push(end === '.' ? 1 : 2);
    if (at.length === 3) break;
  }
  return { of, at };
}
export function comparePlaces(a: { of: BookOf; at: number[] }, b: { of: BookOf; at: number[] }): number {
  const x = [a.of.group, a.of.book, ...a.at], y = [b.of.group, b.of.book, ...b.at];
  for (let i = 0; i < Math.max(x.length, y.length); i++) if (x[i] !== y[i]) return (x[i] ?? -1) - (y[i] ?? -1);
  return 0;
}
