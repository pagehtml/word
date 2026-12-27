// Pieces of Word's XML that more than one step reads.

// In a right-to-left paragraph Word's "left" is the side its lines start at, as "start" is.
export const ALIGN: Record<string, string> = {
  center: 'center', both: 'justify', distribute: 'justify', lowKashida: 'justify', mediumKashida: 'justify', highKashida: 'justify', thaiDistribute: 'justify', start: 'start', end: 'end', left: 'start', right: 'end',
};

export const PARA = /<w:p( [^>]*)?>([\s\S]*?)<\/w:p>/g;
const BOX = /<w:txbxContent>((?:(?!<w:txbxContent>)[\s\S])*?)<\/w:txbxContent>/g;
/**
 * A text box stands inside a run, and its paragraphs inside that run's paragraph. Each box's
 * content is put after the part, behind a comment, so that no paragraph holds another; `whole` puts it back.
 */
export function apart(xml: string): string {
  const boxes: string[] = [];
  // An empty paragraph may be one tag with no end.
  let out = xml.replace(/<w:p((?: [^>]*)?)\/>/g, '<w:p$1></w:p>');
  for (let prev = ''; prev !== out;) {
    prev = out;
    out = out.replace(BOX, (_all, inner: string) => `<w:boxed w:n="${boxes.push(inner) - 1}"/>`);
  }
  return out + boxes.map((b) => `<!--box-->${b}`).join('');
}
/** Where the boxes nobody reads are: Word writes a box twice, and mammoth takes the older form (asMammothReads). */
export function unread(xml: string): (offset: number) => boolean {
  const mark = '<!--box-->', pieces = xml.split(mark), skip = new Set<number>();
  const of = (x: string) => [...x.matchAll(/<w:boxed w:n="(\d+)"\/>/g)].map((m) => +m[1]);
  const add = (k: number) => { if (skip.has(k)) return; skip.add(k); of(pieces[k + 1] ?? '').forEach(add); };
  for (const x of pieces) for (const c of x.matchAll(/<mc:Choice[ >][\s\S]*?<\/mc:Choice>/g)) of(c[0]).forEach(add);
  const at: [number, number][] = [];
  let from = 0;
  pieces.forEach((x, k) => { if (skip.has(k - 1)) at.push([from, from + x.length]); from += x.length + mark.length; });
  return (offset) => at.some(([a, z]) => offset >= a && offset < z);
}
export function whole(xml: string): string {
  const [body, ...boxes] = xml.split('<!--box-->');
  const fill = (x: string): string => x.replace(/<w:boxed w:n="(\d+)"\/>/g, (_all, k: string) => `<w:txbxContent>${fill(boxes[+k])}</w:txbxContent>`);
  return fill(body);
}
export const RUN = /<w:r(?: [^>]*)?>([\s\S]*?)<\/w:r>/g;
const READ = '\ue050', READ_SAYS = '\ue051', READ_END = '\ue052';
/** Text with its reading above it, between signs that say the reading (`rubies` makes elements of the format of them). */
export const readings = (xml: string): string => xml.replace(/<w:r(?: [^>]*)?>\s*(?:<w:rPr>(?:(?!<\/w:rPr>)[\s\S])*<\/w:rPr>)?\s*<w:ruby>([\s\S]*?)<w:rubyBase>([\s\S]*?)<\/w:rubyBase>\s*<\/w:ruby>\s*<\/w:r>/g, (_all, over: string, base: string) => {
  const says = [...over.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((m) => m[1]).join('').replace(/\s+/g, ' ').trim();
  return says ? `<w:r><w:t>${READ}${says}${READ_SAYS}</w:t></w:r>${base}<w:r><w:t>${READ_END}</w:t></w:r>` : base;
});
/** An element of the look alone, with a sign in the text straight in it: it ends before the sign, and starts again after it. */
const AROUND = /<(span|strong|em|u|s|sup|sub|mark)((?: [^>]*)?)>([^<\ue050-\ue052]*)(\ue050[^\ue051]*\ue051|\ue052)([^<]*)<\/\1>/g;
const level = (html: string) => { let n = 0; for (const m of html.matchAll(/<(\/?)([a-z]\w*)[^>]*?(\/?)>/g)) { if (m[3] || /^(br|img)$/.test(m[2])) continue; n += m[1] ? -1 : 1; if (n < 0) return false; } return n === 0; };
export function rubies(html: string): string {
  if (!html.includes(READ)) return html;
  for (let was = ''; was !== html;) { was = html; html = html.replace(AROUND, (_all, tag: string, at: string, a: string, sign: string, z: string) => { const el = (t: string) => (t ? `<${tag}${at}>${t}</${tag}>` : ''); return el(a) + sign + el(z); }); }
  return html.replace(/\ue050([^\ue051]*)\ue051([^\ue050\ue052]*)\ue052/g, (_all, says: string, base: string) => (level(base) && base.replace(/<[^>]*>/g, '') ? `<ruby>${base}<rt>${says}</rt></ruby>` : base)).replace(/\ue050[^\ue051]*\ue051|\ue052/g, '');
}

/** A row that starts after some of the columns, with an empty cell with no borders over them: a table of the format has a cell in every place. */
export const wholeRows = (xml: string) => xml.replace(/<w:tr(?: [^>]*)?>\s*(?:<w:tblPrEx>(?:<w:tblPrExChange [\s\S]*?<\/w:tblPrExChange>|(?!<\/w:tblPrEx>)[\s\S])*<\/w:tblPrEx>\s*)?<w:trPr>(?:<w:trPrChange [\s\S]*?<\/w:trPrChange>|(?!<\/w:trPr>)[\s\S])*<\/w:trPr>/g, (row) => {
  const n = +(/<w:gridBefore [^>]*w:val="(\d+)"/.exec(row.replace(/<w:trPrChange [\s\S]*?<\/w:trPrChange>/g, ''))?.[1] ?? 0), none = ['top', 'left', 'bottom', 'right'].map((s) => `<w:${s} w:val="nil"/>`).join('');
  return n > 0 && n < 64 ? `${row.replace(/<w:(?:gridBefore|wBefore) [^>]*>/g, '')}<w:tc><w:tcPr>${n > 1 ? `<w:gridSpan w:val="${n}"/>` : ''}<w:tcBorders>${none}</w:tcBorders></w:tcPr><w:p/></w:tc>` : row;
});

/**
 * What mammoth passes over with all it holds, as what it reads: text with its reading beside
 * it (ruby) as the text alone, and a simple field as a field written out.
 */
export const flat = (xml: string) => xml
  .replace(/<w:r(?: [^>]*)?>\s*(?:<w:rPr>(?:(?!<\/w:rPr>)[\s\S])*<\/w:rPr>)?\s*<w:ruby>[\s\S]*?<w:rubyBase>([\s\S]*?)<\/w:rubyBase>\s*<\/w:ruby>\s*<\/w:r>/g, '$1')
  // Text in a direction of its own: the words, in the order they are read. An old sign for the end of a line.
  .replace(/<\/?w:(?:dir|bdo)(?: [^>]*)?>/g, '')
  .replace(/<w:cr\s*\/>/g, '<w:br/>')
  // A tab in what a field says (the sign an index sets before its pages) Word writes as a tab beside the words.
  .replace(/<w:tab\/>(<w:instrText(?: [^>]*)?>)/g, '$1\t').replace(/<\/w:instrText><w:tab\/>/g, '\t</w:instrText>')
  .replace(/<w:pgNum\s*\/>/g, '</w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:r>')
  .replace(/<w:fldSimple [^>]*\/>/g, '')
  .replace(/<w:fldSimple [^>]*?w:instr="([^"]*)"[^>]*>/g, '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve">$1</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>')
  .replace(/<\/w:fldSimple>/g, '<w:r><w:fldChar w:fldCharType="end"/></w:r>');

/**
 * A checkbox as the character Word draws, between signs that say what it is (`boxes` makes a checkbox
 * of the format of them). mammoth would write an <input> for both of Word's kinds: a content control,
 * which holds its character as text of its own, and a field of an old form, which has only the state.
 */
/** Checked, and not. No digit: the letters of the text are counted with these in it. */
const ON = '\ue013', OFF = '\ue016', CHECK_SAYS = '\ue014', CHECK_END = '\ue015';
/** The text with the signs of checkboxes alone, as Word shows it. */
export const unboxed = (t: string): string => t.replace(/[\ue013\ue016][^\ue014]*\ue014|\ue015|\ue050[^\ue051]*\ue051|\ue052/g, '');
export const boxes = (html: string): string => html
  .replace(/([\ue013\ue016])([^\ue014]*)\ue014([^\ue015]*)\ue015/g, (_all, on: string, signs: string, t: string) => (t ? `<span role="checkbox" aria-checked="${on === ON}"${signs ? ` data-pagehtml-checkbox-signs="${signs}"` : ''}>${t}</span>` : ''))
  .replace(/[\ue013-\ue016]/g, '');
export function checkboxes(xml: string): string {
  const off = (t: string | undefined) => t !== undefined && /w:val="(?:0|false|off)"/.test(t);
  return xml
    .replace(/<w14:checkbox(?: [^>]*)?>((?:(?!<\/w14:checkbox>)[\s\S])*)<\/w14:checkbox>((?:(?!<w:sdtContent>)[\s\S])*<w:sdtContent>(?:(?!<\/w:sdtContent>|<w:t[ >])[\s\S])*<w:t(?: [^>]*)?>)([^<]*)(?=<\/w:t>)/g, (_all, says: string, before: string, t: string) => {
      const on = /<w14:checked [^>]*w14:val="(?:1|true|on)"/.test(says), sign = (k: string, plain: string) => { const c = new RegExp(`<w14:${k} [^>]*w14:val="([0-9A-Fa-f]{1,6})"`).exec(says)?.[1]; return c ? String.fromCodePoint(Math.min(0x10ffff, parseInt(c, 16))) : plain; };
      const signs = sign('checkedState', '\u2612') + sign('uncheckedState', '\u2610');
      return before + ([...t.trim()].length === 1 ? `${on ? ON : OFF}${signs === '\u2612\u2610' || /[<>&"\ue000-\uf8ff]/.test(signs) ? '' : signs}${CHECK_SAYS}${t}${CHECK_END}` : t);
    })
    .replace(/<w14:checkbox(?: [^>]*)?>[\s\S]*?<\/w14:checkbox>/g, '')
    .replace(/<w:r(?: [^>]*)?>((?:(?!<\/w:r>)[\s\S])*?)<w:fldChar ([^>]*[^/>])>((?:(?!<\/w:fldChar>)[\s\S])*?<w:checkBox>(?:(?!<\/w:fldChar>)[\s\S])*)<\/w:fldChar>\s*<\/w:r>/g, (_all, pr: string, attrs: string, data: string) => {
      const state = data.match(/<w:checked(?: [^>]*)?\/>/)?.[0] ?? data.match(/<w:default(?: [^>]*)?\/>/)?.[0];
      return `<w:r>${pr}<w:t>${state && !off(state) ? `${ON}${CHECK_SAYS}☒` : `${OFF}${CHECK_SAYS}☐`}${CHECK_END}</w:t></w:r><w:r><w:fldChar ${attrs}/></w:r>`;
    })
    .replace(/<w:instrText(?: [^>]*)?>\s*FORMCHECKBOX\s*<\/w:instrText>/g, '');
}

/**
 * The sign of a note that has one of its own stands after its call, as text: it goes on the call, as a number Word counts does.
 * The marks of direction we write beside a call in its run (export.ts) are for Word alone: a call stands apart without them.
 */
export const ownMarks = (xml: string) => xml.replace(/<w:t(?: [^>]*)?>[\u200e\u200f]<\/w:t>\s*(?=<w:(?:foot|end)noteReference\b)/g, '').replace(/(<w:(?:foot|end)noteReference\b[^>]*?) w:customMarkFollows="(?:1|true|on)"([^>]*?)\/>\s*<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g, (_all, a: string, b: string, t: string) => `${a}${b} w:mark="${t.trim().replace(/"/g, '&quot;')}"/>`)
  .replace(/(<w:(?:foot|end)noteReference\b[^>]*\/>)\s*<w:t(?: [^>]*)?>[\u200e\u200f]<\/w:t>/g, '$1');

/**
 * Bookmarks between the cells or the rows of a table, put in the paragraph that comes next in it
 * (or the last one before): mammoth takes a table that holds anything but rows and cells there
 * for one it cannot follow, and gives up on its merged cells.
 */
export function bookmarksIntoCells(xml: string): string {
  const BETWEEN = /(<\/w:tc>|<\/w:tr>|<\/w:tblGrid>|<\/w:trPr>|<w:tr(?: [^>]*)?>)((?:\s*<w:bookmark(?:Start|End)(?: [^>]*)?\/>)+)/;
  let out = '', rest = xml;
  for (let m; (m = BETWEEN.exec(rest)); ) {
    out += rest.slice(0, m.index) + m[1];
    rest = rest.slice(m.index + m[0].length);
    const next = /<w:p(?: [^>]*)?>(?:\s*<w:pPr>[\s\S]*?<\/w:pPr>)?/.exec(rest), end = rest.indexOf('</w:tbl>');
    if (next && (end < 0 || next.index < end)) { const at = next.index + next[0].length; rest = rest.slice(0, at) + m[2] + rest.slice(at); continue; }
    const last = out.lastIndexOf('</w:p>');
    if (last >= 0) out = out.slice(0, last) + m[2] + out.slice(last);
  }
  return out + rest;
}

/** Bookmarks between two paragraphs, into the one after them: a mark on its own there parts a list in two. */
export const bookmarksIntoText = (xml: string): string =>
  xml.replace(/(<\/w:p>)((?:\s*<w:bookmark(?:Start|End)(?: [^>]*)?\/>)+)(\s*<w:p(?: [^>]*[^/])?>(?:\s*<w:pPr>[\s\S]*?<\/w:pPr>)?)/g, '$1$3$2');

/** More fields than this, each begun inside the one before it, are in no document: only in a file made to take the converter's time. */
const FIELDS = 1000;
/**
 * XML whose elements close, each in its place. A parser that repairs would take what is not as text or leave it, and
 * the patterns here look on to the end of the file for an end that is not there; Word opens no such file.
 */
export function closes(xml: string): boolean {
  if (/<!DOCTYPE/i.test(xml.slice(0, 2000))) return false;
  const open: string[] = [];
  let fields = 0;
  for (const m of xml.matchAll(/<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[^>]*>|<(\/?)([^\s\/>"'<!?]+)((?:[^>"']|"[^"]*"|'[^']*')*)>/g)) {
    const name = m[2];
    if (!name) continue;
    if (m[1]) { if (open.pop() !== name) return false; continue; }
    if (!m[3].endsWith('/')) open.push(name);
    if (name === 'w:fldChar') { fields += m[3].includes('"begin"') ? 1 : m[3].includes('"end"') ? -1 : 0; if (fields > FIELDS) return false; }
  }
  return !open.length;
}
