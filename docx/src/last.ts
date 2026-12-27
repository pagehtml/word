// A last line that stands in the middle (`text-align-last: center`). Word aligns a paragraph and
// not a line, so the line goes on a centring tab after a break where our layout started it; a
// paragraph of such lines alone is centred. A hidden bookmark says it, and what the paragraph's
// own alignment is, so that it comes back as it was.

/** Where the lines in the middle start in a paragraph's text; `length`: of the text they are of. */
export interface LastLines { length: number; at: readonly number[] }

const NAME = '_PageHTML_last_';
export const lastName = (jc: string, tab: number, n: number): string => `${NAME}${jc}_${tab}_${n}`;

/** The same out of the file: the break and the tab go, and the paragraph says that its last line is in the middle. */
export function readLast(xml: string): string {
  if (!xml.includes(NAME)) return xml;
  const again = new RegExp(`<w:bookmarkStart [^>]*w:name="${NAME}([a-zA-Z]+)_(\\d+)_\\d+"[^>]*/>`);
  for (let m = again.exec(xml); m; m = again.exec(xml)) {
    const id = / w:id="([^"]+)"/.exec(m[0])?.[1], open = Math.max(xml.lastIndexOf('<w:p>', m.index), xml.lastIndexOf('<w:p ', m.index)), tab = +m[2];
    let after = xml.slice(m.index + m[0].length).replace(new RegExp(`<w:bookmarkEnd [^>]*w:id="${id}"[^>]*/>`), '');
    // Right after it, before any letter.
    if (tab) after = after.replace(/^((?:(?!<w:t[ >]|<\/w:p>)[\s\S])*?)(?:<w:br\/>)?<w:tab\/>/, '$1');
    let before = xml.slice(open, m.index);
    const ppr = /^<w:p(?: [^>]*)?>\s*(?:<w:pPr>[\s\S]*?<\/w:pPr>)?/.exec(before)![0];
    let said = /<w:pPr>/.test(ppr) ? ppr : `${ppr}<w:pPr></w:pPr>`;
    if (tab) said = said.replace(`<w:tab w:val="center" w:pos="${tab}"/>`, '').replace(/<w:tabs>\s*<\/w:tabs>/, '');
    else said = said.replace(/<w:jc [^>]*\/>/, `<w:jc w:val="${m[1]}"/>`);
    if (!said.includes('<w:lastLine')) said = said.replace('<w:pPr>', '<w:pPr><w:lastLine w:val="center"/>');
    before = said + before.slice(ppr.length);
    xml = xml.slice(0, open) + before + after;
  }
  return xml;
}
