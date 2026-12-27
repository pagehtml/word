// Running heads with more than a line of text: a picture, a table, several paragraphs,
// a rule under them. The format holds each as an element out of the text (`position: running`).
// Its paragraphs are read as the document's are: a copy of the
// part stands at the end of the body, between two signs, while the document is converted.
import { readDaf } from './daf';
import { BOX_MARK } from './onpage';
import { apart, flat, PARA } from './xml';
import type { Zip } from './zip';

const OPEN = '\ue030', CLOSE = '\ue031';
/** Before each head in the body: what follows is not the text. */
export const HEAD_MARK = '<!--head-->';

/** What mammoth reads of a header, with the pictures that stand in its lines: what Word places on the page is not in the head (stages ש4 and ש5). */
export const headAsRead = (raw: string) => readDaf(flat(raw.replace(/<mc:Choice[ >][\s\S]*?<\/mc:Choice>/g, '').replace(/<w:([rp])PrChange [\s\S]*?<\/w:\1PrChange>/g, '').replace(/<w:(del|moveFrom) [^>]*[^/]>[\s\S]*?<\/w:\1>/g, '')));
export const PLACED = /<w:drawing(?: [^>]*)?>\s*<wp:anchor[ >][\s\S]*?<\/w:drawing>|<w:pict(?: [^>]*)?>(?:(?!<\/w:pict>)[\s\S])*?position:\s*absolute(?:(?!<\/w:pict>)[\s\S])*?<\/w:pict>/g;
const inPlace = (raw: string) => {
  // A picture both ways: the new one stands in the line only when it says so.
  const both = raw.replace(/<mc:AlternateContent>[\s\S]*?<\/mc:AlternateContent>/g, (all) => (/<wp:anchor[ >]/.test(all) ? '' : all));
  // What is put on the page from it is a part of it; what is left there of the older kind was not read.
  return headAsRead(both).replace(PLACED, (all) => (/<pic:pic[ >]/.test(all) ? all : ''));
};
const SHOWN = /<w:t(?: [^>]*)?>[^<]*[^\s<][^<]*<|<w:fldChar|<w:sym |<pic:pic[ >]|<v:imagedata /;

/** Whether a header needs more than the page's own boxes of text. */
export function isRich(raw: string): boolean {
  const body = apart(inPlace(raw)).split('<!--box-->')[0];
  if (body.includes(BOX_MARK)) return true;
  if (/<w:tbl>/.test(body)) return SHOWN.test(body);
  if (/<pic:pic[ >]|<v:imagedata /.test(body)) return true;
  const shown = [...body.matchAll(PARA)].filter((m) => SHOWN.test(m[2]));
  return shown.length > 1 || (shown.length === 1 && /<w:pBdr>(?:(?!<\/w:pBdr>)[\s\S])*w:val="(?!nil|none)/.test(shown[0][2]));
}

/** The pictures Word places on the page from this header: they are not in it yet. */
export const placedIn = (raw: string) => (headAsRead(raw).match(PLACED) ?? []).filter((x) => /<v:imagedata |<v:textpath /.test(x)).length;

const REL = /<Relationship [^>]*>/g;
const attr = (tag: string, name: string) => tag.match(new RegExp(` ${name}="([^"]*)"`))?.[1];

/** Puts the rich headers the sections name in the body. By relation: the name each has in the format. */
export function headsInBody(zip: Zip): Map<string, string> {
  const out = new Map<string, string>(), names = new Map<string, string>();
  const doc = zip.text('word/document.xml') ?? '', main = zip.text('word/_rels/document.xml.rels');
  if (!main) return out;
  const targets = new Map([...main.matchAll(REL)].map((m) => [attr(m[0], 'Id'), attr(m[0], 'Target')?.replace(/^\/?(?:word\/)?/, '')]));
  let text = doc, rels = '', added = '';
  for (const id of new Set([...doc.matchAll(/<w:(?:header|footer)Reference [^>]*>/g)].map((m) => attr(m[0], 'r:id')))) {
    const target = id && targets.get(id), raw = target ? zip.text(`word/${target}`) : undefined;
    if (!id || !target || !raw || !isRich(raw)) continue;
    if (names.has(target)) { out.set(id, names.get(target)!); continue; }
    const n = names.size + 1, name = `head-${n}`;
    names.set(target, name);
    out.set(id, name);
    const root = raw.match(/<w:(?:hdr|ftr)\b[^>]*>/)?.[0] ?? '';
    for (const [ns, prefix] of root.matchAll(/ xmlns:(\w+)="[^"]*"/g)) if (!text.match(/<w:document\b[^>]*>/)?.[0].includes(` xmlns:${prefix}=`)) text = text.replace('<w:document', `<w:document${ns}`);
    for (const m of (zip.text(`word/_rels/${target}.rels`) ?? '').matchAll(REL)) rels += m[0].replace(/ Id="([^"]*)"/, ` Id="head${n}_$1"`);
    const inner = inPlace(raw).replace(/^[\s\S]*?<w:(?:hdr|ftr)\b[^>]*>/, '').replace(/<\/w:(?:hdr|ftr)>\s*$/, '').replace(/<w:ptab [^>]*>/g, '<w:tab/>').replace(/ r:(id|embed|link|pict)="([^"]*)"/g, ` r:$1="head${n}_$2"`);
    added += `${HEAD_MARK}<w:p><w:r><w:t>${OPEN}${n}</w:t></w:r></w:p>${HEAD_MARK}${inner}${HEAD_MARK}<w:p><w:r><w:t>${CLOSE}</w:t></w:r></w:p>`;
  }
  if (added) {
    zip.set('word/document.xml', text.replace(/<\/w:body>/, () => `${added}</w:body>`));
    zip.set('word/_rels/document.xml.rels', main.replace('</Relationships>', () => `${rels}</Relationships>`));
  }
  return out;
}

const IN_TAGS = '(?:<(?!/?(?:p|h[1-6]|t[dhr]|table|div|[uo]l|li|aside)\\b)[^>]*>)*';
const CUT = new RegExp(`<p(?: [^>]*)?>${IN_TAGS}${OPEN}(\\d+)${IN_TAGS}</p>([\\s\\S]*?)<p(?: [^>]*)?>${IN_TAGS}${CLOSE}${IN_TAGS}</p>`, 'g');
/** The heads taken from the end of the document, for its start: each holds for every page from there on. One no page of the sheet draws goes. */
export function cutHeads(html: string, pages: string): { html: string; heads: string; css: string } {
  const heads: string[] = [], names: string[] = [];
  const rest = html.replace(CUT, (_all, n: string, inner: string) => { if (!pages.includes(`element(head-${n})`)) return ''; names.push(`head-${n}`); heads.push(`<div class="head-${n}">${inner.replace(/ data-pagehtml-block="[^"]*"/g, '')}</div>`); return ''; });
  if (!names.length) return { html: rest, heads: '', css: '' };
  return { html: rest, heads: `${heads.join('\n')}\n`, css: [...names.map((n) => `.${n} { position: running(${n}); }`), `@supports not (position: running(x)) { ${names.map((n) => `.${n}`).join(', ')} { display: none; } }`].join('\n') };
}
