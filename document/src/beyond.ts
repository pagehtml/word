// What a file may say that Word has no equal of, and what goes to Word in its place: the one
// list the editor marks its tools by and the export names what is lost by. The
// text of the format has this list as a table; beyond.test.ts holds the
// two together. What is not here, Word has.

import { say } from './words';

/** `near`: Word has something close to it. `ours`: it has nothing, and the content goes without it. */
export type GapState = 'near' | 'ours';
export interface Gap {
  id: string;
  /** What a reader calls it, in the language of the interface. */
  name: string;
  /** How the file says it, in Markdown. */
  css: string;
  state: GapState;
  /** What stands in Word. */
  word: string;
}

const LIST = [
  { id: 'last-center', css: '`text-align-last: center`', state: 'near' },
  { id: 'daf', css: 'סגנון המונה `pagehtml-daf`', state: 'near' },
  { id: 'clean-numbers', css: '`--pagehtml-hebrew-numbers: clean`', state: 'near' },
  { id: 'opening-word', css: '`div` עם `float`, ובו מילה', state: 'near' },
  { id: 'opening-align', css: '`--pagehtml-opening-align: top`', state: 'ours' },
  { id: 'hung-line', css: '`--pagehtml-opening-word`', state: 'ours' },
  { id: 'line-breaking', css: '`--pagehtml-line-breaking: optimal`', state: 'ours' },
  { id: 'last-filled', css: '`text-align-last: justify` בלי `text-justify: inter-character`', state: 'ours' },
  { id: 'space-limits', css: '`--pagehtml-word-space-max` ו־`--pagehtml-letter-space-max`', state: 'ours' },
  { id: 'last-line', css: '`--pagehtml-last-line-min`', state: 'ours' },
  { id: 'index-order', css: '`--pagehtml-index-order: books`', state: 'near' },
  { id: 'wide-letters', css: '`--pagehtml-wide-letters: auto`', state: 'ours' },
  { id: 'facing-pages', css: '`--pagehtml-facing-pages: balance` ב־`@page`', state: 'ours' },
  { id: 'spread', css: '`data-pagehtml-spread` על שתי תמונות עם `position: absolute`', state: 'near' },
  { id: 'inks', css: '`--pagehtml-ink-rrggbb: device-cmyk(…)`', state: 'ours' },
  { id: 'orphans', css: '`orphans` ו־`widows` מעל 2', state: 'near' },
  { id: 'hyphen-limits', css: '`hyphenate-limit-lines`, ‏`hyphenate-limit-zone` ו־`--pagehtml-hyphenate-caps`, כשהן שונות בין פסקאות', state: 'near' },
  { id: 'line-grid', css: '`line-height-step` בערכים שונים', state: 'near' },
  { id: 'baseline-grid', css: '`line-snap: baseline`', state: 'near' },
  { id: 'column-stretch', css: '`align-content: space-between` על אלמנט עם `columns`', state: 'ours' },
  { id: 'padding', css: '`padding` מעל ומתחת לפסקה בלי מסגרת, או יותר מ־31pt', state: 'near' },
  { id: 'negative-space', css: '`margin-top` או `margin-bottom` שליליים', state: 'near' },
  { id: 'weights', css: '`font-weight` שאינו 400 או 700', state: 'near' },
  { id: 'strike', css: '`text-decoration: line-through` עם צבע, או מנוקד, מקווקו או גלי', state: 'near' },
  { id: 'shadows', css: '`text-shadow` עם יותר מצל אחד ומזוהר אחד', state: 'near' },
  { id: 'see-through', css: '`background-color` עם שקיפות', state: 'near' },
  { id: 'column-rule', css: '`column-rule` שאינו קו שחור דק', state: 'near' },
  { id: 'table-fit', css: '`--pagehtml-table-fit: shrink`', state: 'ours' },
  { id: 'cell-spacing', css: '`border-spacing` בשני ערכים', state: 'near' },
  { id: 'cell-baseline', css: '`vertical-align: baseline` על תא', state: 'near' },
  { id: 'page-colors', css: '`background-color` ב־`@page` עם שם או פסאודו־מחלקה', state: 'near' },
  { id: 'bleed', css: '`bleed` ב־`@page`', state: 'ours' },
  { id: 'side-margins', css: '`margin-left` ו־`margin-right` ב־`@page :first`, או ב־`:left` ו־`:right` שאינם מראה זה של זה', state: 'near' },
  { id: 'hanging', css: '`hanging-punctuation` עם `force-end`, ‏`first` או `last`, ו־`--pagehtml-hanging-part`', state: 'near' },
  { id: 'blank-page', css: '`@page :blank` עם תיבות שוליים', state: 'near' },
  { id: 'far-border', css: '`--pagehtml-page-border` רחוק יותר מ־31pt מהקצה ומהטקסט', state: 'near' },
  { id: 'string-from', css: '`string(name, start)` או `first-except`', state: 'near' },
  { id: 'string-text', css: '`string-set` עם מחרוזת לצד `content()`', state: 'ours' },
  { id: 'note-areas', css: '`--pagehtml-note-area` על הערה, ו־`--pagehtml-note-areas` ב־`@page`', state: 'near' },
  { id: 'around-notes', css: '`around()` ב־`--pagehtml-note-areas`', state: 'near' },
  { id: 'margin-notes', css: '`margin()` ב־`--pagehtml-note-areas`', state: 'near' },
  { id: 'catchword', css: '`pagehtml-first-word(next-page)` בתיבת שוליים', state: 'ours' },
  { id: 'note-line', css: '`@footnote` עם כמה חלקים ב־`border-top-clip`, עם `content` לצד קו, או בתוך `@page` עם שם או פסאודו־מחלקה', state: 'near' },
  { id: 'note-run', css: '`footnote-display: compact` או `inline`', state: 'near' },
  { id: 'head-beside', css: '`element()` בתיבת שוליים אחת, וטקסט באחרת', state: 'near' },
  { id: 'target-text', css: '`target-text()`', state: 'near' },
  { id: 'today', css: '`time` עם `data-pagehtml-today`', state: 'near' },
  { id: 'counted', css: '`counter-set` ו־`::marker` עם מונה של רשימה אחרת', state: 'near' },
  { id: 'called-twice', css: 'שתי `a role="doc-noteref"` לאותו `id`', state: 'near' },
  { id: 'turned-drawing', css: '`rotate`, ‏`scale` ו־`object-view-box` על ציור (SVG)', state: 'ours' },
  { id: 'toned-drawing', css: '`opacity` ו־`filter` על ציור (SVG)', state: 'ours' },
  { id: 'sideways-table', css: '`writing-mode: sideways-rl` או `sideways-lr` על `table`', state: 'near' },
  { id: 'table-in-box', css: '`table` בתוך `div` עם `float`', state: 'near' },
] as const satisfies readonly Omit<Gap, 'name' | 'word'>[];

export type GapId = (typeof LIST)[number]['id'];
export const BEYOND_WORD: readonly (Gap & { id: GapId })[] = LIST.map((g) => ({
  ...g, get name() { return say(`gap.${g.id}`); }, get word() { return say(`gap.${g.id}.word`); },
}));
const BY = new Map<string, Gap & { id: GapId }>(BEYOND_WORD.map((g) => [g.id, g]));
export const gapOf = (id: GapId): Gap => BY.get(id)!;

/** What the editor says of a tool that makes it. */
export const gapSays = (id: GapId): string => { const g = gapOf(id); return say(`gap-says.${g.state}`, { word: g.word }); };
/** What the export says of a document that has it. */
export const gapNote = (id: GapId): string => { const g = gapOf(id); return `${g.name} (${say(`gap-state.${g.state}`)}): ${g.word}`; };
/** The rows of that table. */
export const gapRows = (): string[] => BEYOND_WORD.map((g) => `| ${g.name} | ${/^[`א-ת]/.test(g.css) && g.css.startsWith('`') ? `‏${g.css}` : g.css} | ${say(`gap-state.${g.state}`)} | ${g.word} |`);
