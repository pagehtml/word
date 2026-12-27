// Free families that stand for Word's. A free font is drawn wider than the
// one it stands for: David Libre's Hebrew letters by a tenth, and Tinos's by an eighth. So each
// of Word's fonts has a family of its own here, made of the free files with a size-adjust (CSS
// Fonts 5) for its Hebrew and one for its Latin, with which a line holds as many letters as in
// Word. The numbers are measured: the mean width of the letters, by how often each is written,
// with the space between words. Beside them the height of Word's single line, from the font's
// own metrics (OS/2 and hhea), in parts of its size.
import type { FontFaceRule } from './css';

interface Like {
  /** The names in Word it is for. */
  is: RegExp;
  /** Word's name, in the family's name: "David Libre as David". */
  word: string;
  /** The free families of its Latin and of its Hebrew letters. */
  latin: string; hebrew: string;
  /** size-adjust of each, regular and bold. */
  latinSize: [number, number]; hebrewSize: [number, number];
  /** Word's single line, of the font's size. */
  line: number;
}
const TIMES: [number, number] = [0.884, 0.939], ARIAL: [number, number] = [0.92, 0.894], ONE: [number, number] = [1, 1];
const like = (is: RegExp, word: string, latin: string, hebrew: string, line: number, latinSize = ONE, hebrewSize = hebrew === 'Tinos' ? TIMES : ARIAL): Like => ({ is, word, latin, hebrew, line, latinSize, hebrewSize });

export const LIKES: Like[] = [
  like(/^david/i, 'David', 'Tinos', 'David Libre', 0.984, ONE, [0.893, 0.909]),
  like(/^frank\s?r/i, 'FrankRuehl', 'Tinos', 'Frank Ruhl Libre', 0.93, ONE, [0.881, 0.854]),
  like(/^miriam/i, 'Miriam', 'Tinos', 'Miriam Libre', 1.005, ONE, [0.981, 0.939]),
  like(/^narkisim/i, 'Narkisim', 'Tinos', 'Frank Ruhl Libre', 0.988, [0.963, 0.905], [1.028, 0.995]),
  like(/^(rod|miriam fixed|courier|lucida (console|sans typewriter))/i, 'Courier New', 'Cousine', 'Cousine', 1.133, ONE, ONE),
  like(/^consolas/i, 'Consolas', 'Cousine', 'Cousine', 1.171, [0.916, 0.916], [0.916, 0.916]),
  like(/^calibri/i, 'Calibri', 'Carlito', 'Arimo', 1.221, ONE, [0.873, 0.826]),
  like(/^(candara|corbel)/i, 'Candara', 'Carlito', 'Arimo', 1.221, [1.02, 1.027]),
  like(/^cambria/i, 'Cambria', 'Caladea', 'Tinos', 1.172, [1.045, 1.019]),
  like(/^georgia/i, 'Georgia', 'Gelasio', 'Tinos', 1.136),
  like(/^tahoma/i, 'Tahoma', 'Arimo', 'Arimo', 1.207, [1.008, 1.059], [1.093, 1.119]),
  like(/^verdana/i, 'Verdana', 'Arimo', 'Arimo', 1.215, [1.152, 1.188]),
  like(/^segoe/i, 'Segoe UI', 'Arimo', 'Arimo', 1.33, [1.003, 0.991], [1.029, 1.011]),
  like(/^gisha/i, 'Gisha', 'Arimo', 'Arimo', 1.172, ONE, [0.955, 0.978]),
  like(/^levenim/i, 'Levenim MT', 'Arimo', 'Arimo', 1.32, [1.126, 1.041], [1.035, 0.965]),
  like(/^aharoni/i, 'Aharoni', 'Arimo', 'Arimo', 0.988, [1.081, 1], [0.8, 0.747]),
  like(/^aptos/i, 'Aptos', 'Arimo', 'Arimo', 1.221, [0.967, 0.945]),
  like(/^trebuchet/i, 'Trebuchet MS', 'Arimo', 'Arimo', 1.161, [1.027, 0.991]),
  like(/^century gothic/i, 'Century Gothic', 'Arimo', 'Arimo', 1.226, [1.104, 1.017]),
  like(/^comic sans/i, 'Comic Sans MS', 'Arimo', 'Arimo', 1.394, [1.06, 1.039]),
  like(/^arial narrow/i, 'Arial Narrow', 'Arimo', 'Arimo', 1.147, [0.82, 0.82], [0.754, 0.733]),
  like(/^garamond/i, 'Garamond', 'Tinos', 'Tinos', 1.125, [0.967, 0.99]),
  like(/^(palatino|book antiqua)/i, 'Book Antiqua', 'Tinos', 'Tinos', 1.243, [1.111, 1.075]),
  like(/^(century|bookman)/i, 'Century', 'Tinos', 'Tinos', 1.202, [1.159, 1.228]),
  like(/^constantia/i, 'Constantia', 'Tinos', 'Tinos', 1.221, [1.085, 1.113]),
  like(/^(arial|helvetica)/i, 'Arial', 'Arimo', 'Arimo', 1.15),
  like(/^(times|symbol)/i, 'Times New Roman', 'Tinos', 'Tinos', 1.15),
];
/** A font Word's file names → what stands for it here, if it is one of those. */
export const likeOf = (font: string): Like | undefined => LIKES.find((l) => l.is.test(font));
/** The family that stands for one of Word's. */
export const likeName = (l: Like) => (l.latin === l.hebrew || !/Libre/.test(l.hebrew) ? `${l.latin} as ${l.word}` : `${l.hebrew} as ${l.word}`);
/** Word's fonts for other scripts, and the size at which the free family of the script has their widths: Thai's are drawn by a third smaller. */
const SCRIPT_LIKES: { is: RegExp; word: string; family: string; size: number }[] = [
  { is: /^mangal/i, word: 'Mangal', family: 'Noto Serif Devanagari', size: 1.186 },
  { is: /^(angsana|cordia|browallia|dillenia|eucrosia|freesia|iris|jasmine|kodchiang|lily|th sarabun)/i, word: 'Angsana New', family: 'Noto Serif Thai', size: 0.662 },
  { is: /^(traditional arabic|arabic typesetting|sakkal)/i, word: 'Traditional Arabic', family: 'Amiri', size: 0.8 },
  { is: /^simplified arabic/i, word: 'Simplified Arabic', family: 'Amiri', size: 0.92 },
];
/** What stands for a font in the letters of a script, by the free family that has them. */
export const scriptLike = (font: string, family: string): string => { const l = SCRIPT_LIKES.find((x) => x.family === family && x.is.test(font)); return l ? `${family} as ${l.word}` : family; };
/** The free families such a family is made of, and Word's name in it. */
export const madeOf = (family: string): { families: string[]; word: string } | undefined => {
  const s = SCRIPT_LIKES.find((x) => `${x.family} as ${x.word}`.toLowerCase() === family.toLowerCase());
  if (s) return { families: [s.family], word: s.word };
  const l = / as /.test(family) ? LIKES.find((x) => likeName(x).toLowerCase() === family.toLowerCase()) : undefined;
  return l && { families: [...new Set([l.latin, l.hebrew])], word: l.word };
};
/** Word's single line in its fonts for other scripts, and others that have no family here. */
/** Fonts of Chinese, Japanese and Korean, by either of their names: off a grid of lines Word takes their letters' height, with no gap, and three tenths more (measured). */
const EASTERN: [RegExp, number][] = [
  [/^@?(malgun|맑은)/i, 1.33], [/^@?(microsoft (yahei|jhenghei)|微软雅黑|微軟正黑)/i, 1.32], [/^@?(yu (gothic|mincho)(?! ui)|游(ゴシック|明朝))/i, 1.287], [/^@?(meiryo(?! ui)|メイリオ)/i, 1.5], [/^@?(dengxian|等线)/i, 1.042],
  [/^@?(n?simsun|simhei|fangsong|kaiti|新?宋体|黑体|仿宋|楷体|batang|gulim|dotum|gungsuh|바탕|굴림|돋움|궁서|p?mingliu|新?細明體|ms (p?gothic|p?mincho|ui gothic)|[mｍ][sｓ][ 　]?[pｐ]?[ 　]?(ゴシック|明朝))/i, 1],
];
const LINES: [RegExp, number][] = [
  [/^mangal/i, 1.68], [/^(nirmala|yu gothic ui)/i, 1.33], [/^angsana/i, 1.351], [/^cordia/i, 1.386], [/^th sarabun/i, 1.31], [/^(raavi|latha)/i, 1.66], [/^gautami/i, 1.906], [/^tunga/i, 1.77], [/^kartika/i, 1.426],
  [/^traditional arabic/i, 1.495], [/^simplified arabic/i, 1.658], [/^dubai/i, 1.688], [/^sylfaen/i, 1.317],
  ...EASTERN.map(([re, n]): [RegExp, number] => [re, +(n * 1.3).toFixed(3)]), [/^meiryo ui/i, 1.27], [/^arial unicode/i, 1.34], [/^arial black/i, 1.41], [/^impact/i, 1.22], [/^monotype corsiva/i, 1.122], [/^gill sans mt/i, 1.16], [/^palatino linotype/i, 1.349],
];
/** The same of the free families themselves, from their own files: a document may be written in one, and Word may have it. */
const FREE: Record<string, number> = { 'david libre': 1, 'frank ruhl libre': 1.291, 'miriam libre': 1.313, 'noto serif hebrew': 1.186, 'noto rashi hebrew': 1.186, 'noto serif': 1.362, amiri: 1.758, carlito: 1.221, caladea: 1.15, gelasio: 1.27, cousine: 1.133 };
/** Word's single line in a font, in parts of its size: 1.15 (Times New Roman, Arial) where the font is not known. */
export const singleLine = (font: string | undefined): number => { const f = (font ?? '').replace(/^.* as /, ''); return FREE[f.toLowerCase()] ?? LINES.find(([re]) => re.test(f))?.[1] ?? likeOf(f)?.line ?? 1.15; };

const HEBREW = /U\+0?59[0-9A-F]|U\+0?5D0/i;
/**
 * The faces of these families, from the free families' own: the same files, each with its
 * size. `faces` are all of an app's, in its order. A face that is one file for all its
 * letters stays with the one size its Latin has.
 */
export function likeFaces<T extends Pick<FontFaceRule, 'family' | 'weight' | 'style' | 'unicodeRange' | 'sizeAdjust'>>(faces: readonly T[]): T[] {
  const scripts = SCRIPT_LIKES.flatMap((l) => faces.filter((f) => f.family === l.family).map((f): T => ({ ...f, family: `${l.family} as ${l.word}`, sizeAdjust: l.size })));
  return [...scripts, ...LIKES.flatMap((l) => faces.flatMap((f): T[] => {
    // The Hebrew ones have no italic: beside an italic for Latin they would not be drawn at all in italic text, and alone they are slanted.
    if (f.style === 'italic' && /Libre/.test(l.hebrew)) return [];
    const hebrew = HEBREW.test(f.unicodeRange ?? '');
    if (f.family !== (hebrew ? l.hebrew : l.latin)) return [];
    const size = (hebrew ? l.hebrewSize : l.latinSize)[f.weight > 500 ? 1 : 0];
    return [{ ...f, family: likeName(l), ...(size === 1 ? {} : { sizeAdjust: size }) }];
  }))];
}
