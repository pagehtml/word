// What the Word file holds that the book leaves out or changes, for the
// import report.
//
// Read from the original XML, not from mammoth's messages: mammoth says nothing about most
// of what it drops (text boxes it skips, tracked deletions, reviewer comments, headers).
// An image's size in Word (wp:extent) is put back here instead of only reported, by a number the
// picture carries through mammoth (markPictures). Tables are put back by their order (tables.ts).
import { unboxed } from './xml';
import { turnedBy } from '../../document/src/image';
import { say, number } from '../../document/src/words';
import { beside, dressCss, dressed, readAnchor, type Anchor, type Area, type Beside, type Dressed } from './beside';
import { placeCss } from './onpage';

export interface Notice {
  /** 'lost': text or content that is not in the book. 'changed': in the book, but not as in Word. 'ok': restored. */
  level: 'lost' | 'changed' | 'ok';
  text: string;
  /** It is of these fonts of the file, each with the free one that stands for it. */
  swapped?: [font: string, by: string][];
}

export interface Parts {
  /** word/document.xml, footnotes.xml and endnotes.xml as they were. */
  doc: string;
  notes: string;
  /** Tracked insertions and deletions, counted in the original XML. */
  tracked: number;
  /** Changes of the settings of a section, and of cells made one: they come in as taken. */
  pages?: number;
  /** Drawn shapes with no text (arrows, frames, lines) that were not read. */
  shapes: number;
}

/**
 * The XML as mammoth reads it: of Word's alternate content it takes the fallback (VML)
 * and skips the choice, and it skips deleted and moved-away text. Counting anything else
 * would count pictures and text boxes twice.
 */
export function asMammothReads(xml: string): string {
  return xml
    .replace(/<mc:Choice[ >][\s\S]*?<\/mc:Choice>/g, '')
    .replace(/<w:moveFrom [^>]*>[\s\S]*?<\/w:moveFrom>/g, '')
    .replace(/<w:del [^>]*[^/]>[\s\S]*?<\/w:del>/g, '');
}

const count = (s: string, re: RegExp) => (s.match(re) ?? []).length;
const letters = (s: string) => unboxed(s).replace(/\s+/g, '').length;
/** The text Word shows: w:t runs (deleted text is w:delText, so it is not counted). */
export const decode = (s: string) =>
  s.replace(/&#x([0-9a-f]+);/gi, (_m, h: string) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&#(\d+);/g, (_m, d: string) => String.fromCodePoint(+d))
    .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
/** The text Word shows: w:t runs (deleted text is w:delText, so it is not counted). */
const wordText = (xml: string) =>
  decode((xml.match(/<w:t(?: [^>]*)?>[^<]*<\/w:t>/g) ?? []).map((t) => t.replace(/<[^>]+>/g, '')).join(''));
const htmlText = (html: string) => decode(html.replace(/<[^>]+>/g, ''));

// ---- Restored: image size ---------------------------------------------------------------

/**
 * A picture's number is carried through mammoth between private-use characters: at the head of its
 * alternative text, and for old VML, whose text mammoth does not read, as text before it (picturesNumbered).
 */
const PIC = /\ue020(\d+)\ue021/;
export interface Drawn { mm: number | null; ratio?: string; /** Its height too, in points. */ high?: number; anchor?: Anchor; look?: Dressed; cropped?: boolean; /** The column it is in, when text can stand beside it there. */ area?: Area }

const UNIT: Record<string, number> = { pt: 1, in: 72, pc: 12, cm: 72 / 2.54, mm: 72 / 25.4, px: 0.75 };
/** A length in a VML shape's style, in points. One with no unit is in its group's coordinates: `scale` points each. */
const vmlLength = (style: string, name: string, scale: number | undefined): number | undefined => {
  const m = style.match(new RegExp(`(?:^|;)\\s*${name}:\\s*([\\d.]+)([a-z]*)`));
  const k = m && (m[2] ? UNIT[m[2]] : scale);
  return k ? +m![1] * k : undefined;
};
const styleOf = (tag: string) => tag.match(/ style="([^"]*)"/)?.[1] ?? '';

/**
 * Number every picture mammoth may turn into an <img>, and read how Word draws each: DrawingML
 * (wp:inline and wp:anchor, by their wp:extent in EMU) and old VML (<v:imagedata>, by the
 * style of its v:shape), at the end of `drawn`. Pictures drawn together as one group have no number: mammoth passes over them.
 */
export function markPictures(xml: string, drawn: Drawn[], scheme: (name: string) => string | undefined = () => undefined): string {
  const mark = (d: Drawn) => `\ue020${drawn.push(d) - 1}\ue021`;
  const out = xml.replace(/<wp:(inline|anchor)[ >](?:(?!<wp:(?:inline|anchor)[ >])[\s\S])*?<\/wp:\1>/g, (all, kind: string) => {
    if (!/<a:graphicData[^>]*>\s*<pic:pic[ >]/.test(all)) return all;
    const ext = all.match(/<wp:extent [^>]*>/)?.[0] ?? '';
    const cx = +(ext.match(/ cx="(\d+)"/)?.[1] ?? 0), cy = +(ext.match(/ cy="(\d+)"/)?.[1] ?? 0);
    const n = mark({
      mm: cx ? cx / 36000 : null, ratio: cx && cy ? `${cx} / ${cy}` : undefined, high: cy / 12700, ...(kind === 'anchor' ? { anchor: readAnchor(all) } : {}),
      look: dressed(all, scheme),
    });
    return all.replace(/<wp:docPr((?: [^>]*?)?)(\/?)>/, (_tag, attrs: string, end: string) => {
      const said = (name: string) => { const t = attrs.match(new RegExp(` ${name}="([^"]*)"`))?.[1]; return t?.trim() ? t : undefined; };
      return `<wp:docPr${attrs.replace(/ descr="[^"]*"/, '')} descr="${n}${said('descr') ?? said('title') ?? ''}"${end}>`;
    });
  });
  // The groups around each VML picture, for the size of a unit in the inmost one.
  const groups: (number | undefined)[] = [];
  let shape = '';
  return out.replace(/<v:group(?: [^>]*)?>|<\/v:group>|<v:(?:shape|rect|roundrect) [^>]*>|<v:imagedata [^>]*>/g, (tag) => {
    const scale = groups[groups.length - 1];
    if (tag === '</v:group>') groups.pop();
    else if (tag.startsWith('<v:group')) {
      const w = vmlLength(styleOf(tag), 'width', scale), units = +(tag.match(/ coordsize="(\d+)/)?.[1] ?? 1000);
      groups.push(w && units ? w / units : undefined);
    } else if (!tag.startsWith('<v:imagedata')) shape = tag;
    else {
      const w = vmlLength(styleOf(shape), 'width', scale), h = vmlLength(styleOf(shape), 'height', scale);
      const n = mark({ mm: w ? (w * 25.4) / 72 : null, ratio: w && h ? `${+w.toFixed(2)} / ${+h.toFixed(2)}` : undefined, cropped: / crop(?:left|right|top|bottom)="[1-9-]/.test(tag) });
      return tag.replace('<v:imagedata', `<v:imagedata data-n="${n}"`);
    }
    return tag;
  });
}

/** The numbers of old VML pictures as text, for mammoth: written last, so that no reading of the text meets them. */
export const picturesNumbered = (xml: string) => xml.replace(/<v:imagedata data-n="(\ue020\d+\ue021)"/g, '<w:t>$1</w:t><v:imagedata');

/** Each <img>, by its number, at the size and in the shape Word draws it: written as aspect-ratio, so a picture shrunk to the line or the page keeps it. */
export function restoreImages(html: string, all: Drawn[], doc: string): { html: string; notices: Notice[] } {
  const sizes: Drawn[] = [], placed: Beside[] = [];
  let other = 0, inLine = 0, tight = 0, onPage = 0;
  const out = html.replace(/(?:\ue020(\d+)\ue021)?(<img [^>]*>)/g, (_all, before: string | undefined, img: string) => {
    const n = before ?? img.match(PIC)?.[1], d = n === undefined ? undefined : all[+n];
    // The format holds PNG and JPEG; Word also keeps drawings (EMF, WMF) and others.
    if (!/ src="data:image\/(?:png|jpe?g|svg\+xml)[;,]/.test(img)) other++;
    const plain = img.replace(PIC, '').replace(/ alt=""/, '');
    if (!d) return plain;
    sizes.push(d);
    if (!d.mm) return plain;
    const w = (d.mm * 72) / 25.4, h = d.high ?? w, spare = d.look?.turn ? turnedBy(w, h, d.look.turn) : { x: 0, y: 0 }, css = [`width:${d.mm.toFixed(1)}mm`, ...(d.ratio ? [`aspect-ratio:${d.ratio}`] : []), ...(d.look ? dressCss(d.look) : [])];
    const a = d.anchor && d.anchor.wrap !== 'none' && d.area ? beside(d.anchor, w + 2 * spare.x, d.area, spare) : undefined;
    if (d.anchor && !a && d.area) {
      // On the page: what a turn takes around it is no part of its place, and it may be wider than its column.
      css.push('max-width:none', placeCss(d.anchor, w, h, d.area, undefined, d.anchor.z ?? (d.anchor.behind ? -1 : 0)));
      onPage++;
    } else if (a) { css.push(a.css); placed.push(a); if (d.anchor!.tight) tight++; } else {
      if (d.anchor) inLine++;
      if (Math.abs(spare.x) > 0.05 || Math.abs(spare.y) > 0.05) css.push(`margin:${spare.y.toFixed(2)}pt ${spare.x.toFixed(2)}pt`);
    }
    const tag = plain.replace('<img ', `<img style="${css.join(';')}" `);
    // Its height is from the top of its paragraph.
    return a && d.anchor!.v.from === 'paragraph' ? `\ue022${tag}\ue023` : tag;
  }).replace(/(<(?:p|h[1-6]|li|t[dh])(?: [^>]*)?>)((?:(?!<\/?(?:p|h[1-6]|li|t[dh]|table|[uo]l)[ >])[\s\S])*)/g, (all, open: string, inner: string) => {
    if (!inner.includes('\ue022')) return all;
    const first: string[] = [];
    let depth = 0;
    // One in a link or a tracked change stays in it.
    const rest = inner.replace(/<(\/?)(?:a|ins|del)(?: [^>]*)?>|\ue022([^\ue023]*)\ue023/g, (t, end: string | undefined, img: string | undefined) => {
      if (img === undefined) { depth += end ? -1 : 1; return t; }
      if (depth) return img;
      first.push(img);
      return '';
    });
    return `${open}${first.join('')}${rest}`;
  }).replace(/[\ue022\ue023]/g, '');
  const notices: Notice[] = [];
  const sized = sizes.filter((d) => d.mm).length, own = sizes.length - sized;
  if (sized) notices.push({ level: 'ok', text: say('import.images-sized', { sized }) });
  if (own) notices.push({ level: 'changed', text: say('import.images-own-size', { count: own }) });
  const of = (k: 'cropped') => sizes.filter((s) => s[k]).length;
  if (placed.length) notices.push({ level: 'ok', text: say('import.images-beside', { count: placed.length }) });
  if (onPage) notices.push({ level: 'ok', text: say('import.images-on-page', { count: onPage }) });
  notices.push(...besideNotices(placed));
  if (tight) notices.push({ level: 'changed', text: say('import.images-tight', { count: tight }) });
  if (inLine) notices.push({ level: 'changed', text: say('import.images-in-text', { count: inLine }) });
  if (of('cropped')) notices.push({ level: 'changed', text: say('import.images-cropped', { count: of('cropped') }) });
  const toned = sizes.filter((s) => s.look?.lost).length;
  if (toned) notices.push({ level: 'changed', text: say('import.images-toned', { count: toned }) });
  const lost = count(doc, /<pic:pic[ >]/g) + count(doc, /<v:imagedata /g) - sizes.length;
  if (lost > 0) notices.push({ level: 'lost', text: say('import.images-lost', { count: lost }) });
  if (other) notices.push({ level: 'lost', text: say('import.images-format', { count: other }) });
  return { html: out, notices };
}

// ---- Reported ---------------------------------------------------------------------------
/** The verb agrees: one item takes the singular form. */

/** What of the places of things beside the text is not as Word has it. */
export function besideNotices(placed: Beside[]): Notice[] {
  const out: Notice[] = [], moved = placed.filter((p) => p.moved).length;
  if (moved) out.push({ level: 'changed', text: say('import.fixed-places', { count: moved }) });
  return out;
}

/** Letters of a piece of HTML, for text the converter takes out on purpose. */
export const lettersOf = (html: string) => letters(htmlText(html));

export function inspect(parts: Parts, html: string): { notices: Notice[]; coverage: number } {
  const { doc, notes } = parts;
  const out: Notice[] = [];

  // How much of Word's text reached the book, as a share of letters.
  // A live number in an index stands between marks of the converter's own (works.ts).
  const expected = letters((wordText(doc) + wordText(notes)).replace(/\ue010\d+\ue011|\ue012/g, ''));
  const got = letters(htmlText(html).replace(/↑/g, ''));
  const coverage = expected ? Math.min(1, got / expected) : 1;

  const boxes = count(doc, /<w:txbxContent>/g);
  if (boxes) {
    // A box counts as in the book when the start of its text is found there.
    const flat = htmlText(html).replace(/\s+/g, '');
    const texts = (doc.match(/<w:txbxContent>[\s\S]*?<\/w:txbxContent>/g) ?? []).map((b) => wordText(b).replace(/\s+/g, '')).filter(Boolean);
    const missing = texts.filter((t) => !flat.includes(t.slice(0, 24)));
    const lost = letters(missing.join(''));
    if (missing.length) out.push({ level: 'lost', text: say('import.boxes-lost', { count: missing.length, letters: number(lost) }) });
    if (texts.length > missing.length) out.push({ level: 'changed', text: say('import.boxes-as-paragraphs', { count: texts.length - missing.length }) });
  }
  const shapes = parts.shapes;
  if (shapes > 0) out.push({ level: 'lost', text: say('import.shapes-lost', { count: shapes }) });
  const lines = count(doc, /<v:rect [^>]*o:hr="t"/g);
  if (lines) out.push({ level: 'lost', text: say('import.rules-lost', { count: lines }) });
  const smart = count(doc, /<dgm:relIds /g);
  if (smart) out.push({ level: 'lost', text: say('import.smart-art-lost', { count: smart }) });
  const charts = count(doc, /<cx?:chart /g);
  if (charts) out.push({ level: 'lost', text: say('import.graphs-lost', { count: charts }) });
  const math = count(doc, /<m:oMath>/g);
  if (math) out.push({ level: 'lost', text: say('import.equations-lost', { count: math }) });

  if (parts.tracked) out.push({ level: 'changed', text: [say('import.tracked', { count: parts.tracked }), parts.pages ? say('import.tracked-sections', { count: parts.pages }) : ''].filter(Boolean).join(' ') });

  if (coverage < 0.995) out.unshift({ level: 'lost', text: say('import.coverage', { coverage: (coverage * 100).toFixed(1) }) });
  return { notices: out, coverage };
}
