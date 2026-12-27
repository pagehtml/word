// A Word file as PageHTML and back, for a program of anyone. Few names, and all of them written in types.ts: what is behind them
// may change with no word to whoever uses this.
import { coverOf } from '../../check/font';
import { Doc } from '../../document/src/model';
import { FileError, readHtml } from '../../document/src/parse';
import { GENERIC, chooseFonts, usage, type AppFace } from '../../document/src/fonts';
import { PROFILE_VERSION, type ReadResult } from '../../document/src/html';
import { say } from '../../document/src/words';
import { withFonts, withoutPart } from '../../document/src/write';
import { withoutCode } from '../../document/src/code';
import { convertDocx, type Converted } from '../../docx/src/convert';
import { toDocx } from '../../docx/src/export';
import { Zip } from '../../docx/src/zip';
import { draws } from '../../fonts/draws';
import { aboutFont, embeddingOf, sfntToWoff, woffToSfnt } from '../../fonts/woff';
import { setBrotliDecoder } from '../../fonts/woff2';
import { languageOf } from './language';
import { inDrawings, withRealNames } from './names';
import { withPictures } from './pictures';
import type { Api, Font, Notice } from './types';

export type * from './types';
export const useBrotli: Api['useBrotli'] = (decode) => setBrotliDecoder(decode);

/** The file is not one that can be read, in words for whoever brought it. */
export class NotReadError extends Error { constructor(message: string, cause?: unknown) { super(message, { cause }); this.name = 'NotReadError'; } }

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;');
const plain = (s: string) => s.replace(/[\u00ad\ufffc]/g, '').replace(/\s+/g, ' ').trim();
const starts = (b: Uint8Array, ...sig: number[]) => sig.every((x, i) => b[i] === x);

export const fromWord: Api['fromWord'] = async (file, options = {}) => {
  if (starts(file, 0xd0, 0xcf, 0x11, 0xe0)) throw new NotReadError(say('open.old-doc', { doc: '.doc', docx: '.docx' }));
  if (!starts(file, 0x50, 0x4b, 3, 4)) throw new NotReadError(say('open.not-a-document'));
  const given = (options.fonts ?? []).map(faceOf);
  let c: Converted;
  try { c = await convertDocx(new Uint8Array(file).buffer); } catch (e) { throw new NotReadError(e instanceof FileError ? e.message : say('open.docx-broken'), e); }

  const pictures = withPictures(c.html), body = inDrawings(pictures.html), css = withRealNames(c.css);
  const its = readHtml(`<!DOCTYPE html><html lang="he"><head><style>${css}</style></head><body>${body}</body></html>`), text = its.blocks.map((b) => b.text);
  const language = options.language ?? languageOf(text.join('\n'));
  const title = plain(options.title ?? titleOf(file) ?? its.blocks.find((b) => /^h[1-6]$/.test(b.type) && plain(b.text))?.text ?? '') || 'Document';
  const html = `<!DOCTYPE html>\n<html lang="${esc(language).replace(/"/g, '&quot;')}">\n<head>\n<meta charset="utf-8">\n<title>${esc(title)}</title>\n<meta name="pagehtml" content="${PROFILE_VERSION}">${c.track ? '\n<meta name="pagehtml-track" content="on">' : ''}\n<style>${css}</style>\n</head>\n<body>\n${body}\n</body>\n</html>\n`;

  const { faces: carried, notices } = carriedIn(c), fonts = fontsFor(its, [...given, ...carried], given.map((f) => f.family));
  const told = c.report.notices.map((n): Notice => ({ level: n.level, text: n.text.replaceAll(' ← ', ' → ') })), odd = pictures.odd ? say('import.images-format', { count: pictures.odd }) : undefined, titled = say('import.details-lost', { details: say('import.details.title') });
  return {
    html: fonts.in.length ? withFonts(html, fonts.in) : html, title, language, sealed: fonts.in.length > 0, missing: fonts.missing,
    notices: [
      // The converter counts a GIF among the pictures that are not shown. Here it was turned into one that is.
      ...told.filter((n) => n.text !== odd && n.text !== titled), ...(pictures.unshown ? [{ level: 'lost' as const, text: say('import.images-format', { count: pictures.unshown }) }] : []),
      ...notices, ...fonts.notices,
    ],
  };
};
/** The title among the properties of the Word file. */
function titleOf(file: Uint8Array): string | undefined {
  const said = Zip.open(new Uint8Array(file).buffer).text('docProps/core.xml')?.match(/<dc:title(?:\s[^>]*)?>([^<]*)<\/dc:title>/)?.[1];
  return said && plain(said.replace(/&(?:#x([\da-f]+)|#(\d+)|(quot|apos|lt|gt|amp));/gi, (whole, hex?: string, dec?: string, name?: string) => (name ? { quot: '"', apos: "'", lt: '<', gt: '>', amp: '&' }[name.toLowerCase()] ?? whole : String.fromCodePoint(Math.min(hex ? parseInt(hex, 16) : Number(dec), 0x10ffff))))) || undefined;
}

type Face = AppFace & { given?: true };
const faceIn = (family: string, sfnt: Uint8Array, weight: number, style: 'normal' | 'italic'): Face => {
  const covers = coverOf(sfnt);
  return { family, weight, style, data: sfntToWoff(sfnt), format: 'woff', covers: (cp) => draws(covers, cp), embeddable: embeddingOf(sfnt).editable };
};
function faceOf(f: Font): Face {
  let sfnt: Uint8Array;
  try { sfnt = woffToSfnt(f.data); if (aboutFont(sfnt).not) throw new Error('it is of a kind that is not drawn'); } catch (e) { throw new TypeError(`the font ${f.family} cannot be read: ${(e as Error).message}`, { cause: e }); }
  const face = faceIn(f.family, sfnt, f.weight ?? 400, f.italic ? 'italic' : 'normal');
  if (!face.embeddable) throw new TypeError(`the font ${f.family} says that it may not be put into a document that others can edit`);
  return face;
}

/** The fonts the Word file itself holds, that may go on into another file. */
function carriedIn(c: Converted): { faces: Face[]; notices: Notice[] } {
  const faces: Face[] = [], unread = new Set<string>(), named = (all: Iterable<string>) => [...new Set(all)].map((f) => `"${f}"`).join(', ');
  for (const f of c.fonts) try { if (aboutFont(f.data).not) throw new Error('not drawn'); faces.push(faceIn(f.family, f.data, f.weight, f.style)); } catch { unread.add(f.family); }
  const kept = faces.filter((f) => f.embeddable), bound = faces.filter((f) => !f.embeddable), notices: Notice[] = [];
  if (bound.length) notices.push({ level: 'changed', text: `Fonts in the Word file that may not go on into another file were left out: ${named(bound.map((f) => f.family))}` });
  if (unread.size) notices.push({ level: 'changed', text: `Fonts in the Word file that could not be read were left out: ${named(unread)}` });
  return { faces: kept, notices };
}

/** Fonts for every character, or none at all: a file with fonts that lack one is not valid, and a file with none is. */
function fontsFor(its: ReadResult, faces: Face[], fallback: string[]): { in: ReturnType<typeof chooseFonts>['fonts']; missing: string[]; notices: Notice[] } {
  if (!faces.length) return { in: [], missing: [], notices: [] };
  const same = (a: string, b: string) => a.toLowerCase() === b.toLowerCase(), doc = new Doc(its.blocks), of = [...new Set(fallback)], lacks = new Set<number>();
  for (const { style, chars } of usage(doc, its.page).values()) {
    const names = [...style.fontFamily.filter((f) => !GENERIC.has(f.toLowerCase())), ...of], mine = faces.filter((f) => names.some((n) => same(n, f.family)));
    for (const cp of chars) if (!mine.some((f) => f.covers(cp))) lacks.add(cp);
  }
  const missing = [...lacks].map((cp) => String.fromCodePoint(cp));
  if (missing.length) return { in: [], missing, notices: [{ level: 'changed', text: `No font was put into the file: those ${fallback.length ? 'that were given' : 'of the Word file'} have no ${missing.slice(0, 10).join(' ')}${missing.length > 10 ? ` and ${missing.length - 10} more` : ''}` }] };
  return { in: chooseFonts(doc, { faces: (family) => faces.filter((f) => same(f.family, family)), fallback: of, substitutes: of }, [], its.page).fonts, missing, notices: [] };
}

export const toWord: Api['toWord'] = async (file, options = {}) => {
  const text = typeof file === 'string' ? file : new TextDecoder().decode(file);
  if (text.includes('\0') || !/<[a-z!]/i.test(text)) throw new NotReadError(say('open.not-a-document'));
  let its: ReadResult;
  try { its = readHtml(withoutCode(withoutPart(text)), [], { hidden: true }); } catch (e) { throw e instanceof FileError ? new NotReadError(e.message, e) : e; }
  const root = its.tree.root as Node, html = root.childNodes?.find((n) => n.tagName === 'html'), title = html?.childNodes?.find((n) => n.tagName === 'head')?.childNodes?.find((n) => n.tagName === 'title');
  const made = toDocx(new Doc(its.blocks), its.page, { title: options.title ?? (plain(title?.childNodes?.map((n) => n.value ?? '').join('') ?? '') || undefined), lang: html?.attrs?.find((a) => a.name === 'lang')?.value.trim() || undefined });
  return { bytes: made.bytes, notices: [...made.report].map(([what, n]) => ({ level: 'lost', text: n > 1 ? `${what} (${n})` : what })) };
};
interface Node { tagName?: string; value?: string; attrs?: { name: string; value: string }[]; childNodes?: Node[] }
