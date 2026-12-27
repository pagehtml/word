import { madeOf } from '../../document/src/like';

/** What a computer most often has, of the kind of each free family. */
const AT_HAND: Record<string, string> = { Arimo: 'Arial', Carlito: 'Arial', Cousine: 'Courier New' };

/**
 * The converter names a family of its app for each of Word's fonts: "Arimo as Verdana". Nobody else has a family of that name, so
 * here the chain has Word's own font, then the free ones that are like it, then one of its kind that is on most computers.
 */
export const withRealNames = (css: string): string => css.replace(/"([^"<>;{}]+ as [^"<>;{}]+)"/g, (whole, family: string) => realOf(family)?.map((f) => `"${f}"`).join(', ') ?? whole);
/** The same in the drawings of the text, which are SVG in an address. */
export const inDrawings = (html: string): string => html.replace(/(font-family=%22)([^%"<>]+)(?=%22)/g, (_, a: string, all: string) => a + [...new Set(all.split(/,\s*/).flatMap((f) => realOf(f) ?? [f]))].join(', '));

function realOf(family: string): string[] | undefined {
  const made = madeOf(family);
  // One made for Hebrew letters comes first: the other has them too, in another form.
  const free = made && [...made.families].sort((a, b) => Number(b.endsWith(' Libre')) - Number(a.endsWith(' Libre')));
  return made && [...new Set([made.word, ...free!, ...made.families.flatMap((f) => AT_HAND[f] ?? [])])];
}
