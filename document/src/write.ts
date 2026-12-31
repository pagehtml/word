// Saving a PageHTML file: the content, then
// one marked part after it with what the last layout found (checkpoints) and
// the renderer. Layout and renderer are services the app or the converter hands in once,
// when it creates the writer, so that this package imports neither.
//
// The part:
//   <div hidden data-pagehtml-renderer><script type="application/x-pagehtml-checkpoints">BASE64</script>…</div>
// right before </body>. Every reader ignores it: script is display: none, and it is not
// content. Without it, what is written is content and not yet a file.

import { parse, serialize } from 'parse5';
import { chooseFonts, FONTS_NOTE, ownFonts, treeOf, type EmbeddedFont, type FontChoice, type FontsFor, type FontSource } from './fonts';
import { Doc } from './model';
import { readHtml } from './parse';
import { writeDoc } from './serialize';
import { asContent, CHECKPOINTS_TYPE, CONFIG_TYPE, PART, pieceText, RENDERER_TYPE, structureOf, unsettled, type Structure } from './structure';
import { quoted } from './cssstring';
import { CALLS_CSS } from './style';
import { withoutPrint, withPrint, type Laid } from './print';

export type { EmbeddedFont } from './fonts';

export const PART_START = `<div hidden ${PART}>`;
export const PART_END = '</div>';
export { CHECKPOINTS_TYPE, CONFIG_TYPE, RENDERER_TYPE };

export interface SaveInput {
  /**
   * The document as the editor has it, even right after typing: written over the
   * file it was read from (serialize.ts), so what the model does not hold stays as it was.
   */
  doc?: Doc;
  /** Or the content as HTML: a whole file in the format, as a converter writes it. A part already in it is replaced. */
  html?: string;
  /**
   * Fonts to embed, in the order they are defined (where two faces of a family cover a
   * character, the last defined wins). They replace those an earlier save embedded. Without
   * them, the writer chooses from the app's fonts (SaveServices.fonts).
   */
  fonts?: EmbeddedFont[];
  /** What it is written for, when the writer chooses: a file, unless it is said. */
  to?: FontsFor;
}

/** The sheet of the fonts a save embeds starts with this note to the next one, which puts others in its place. No reader needs it. */
const FONTS_START = `<style>${FONTS_NOTE}`;

const MIME = { woff: 'font/woff', woff2: 'font/woff2', truetype: 'font/ttf', opentype: 'font/otf' } as const;

/** The file with these fonts embedded in one style element at the end of the head, in place of the fonts an earlier save embedded; and with the rule of the notes' calls, when it has calls and no such rule. */
export function withFonts(html: string, fonts: EmbeddedFont[]): string {
  // A file may have more than one: those of a program that did not know the note, and wrote its own beside them.
  for (let a = html.indexOf(FONTS_START); a >= 0; a = html.indexOf(FONTS_START, a)) html = html.slice(0, a) + html.slice(html.indexOf('</style>', a) + '</style>'.length);
  // A file with notes that does not tell a browser of them (it came from elsewhere, or is older): told here.
  const calls = /<a [^>]*role="doc-noteref"/.test(html) && !html.includes('unicode-bidi') ? [CALLS_CSS] : [];
  if (!fonts.length && !calls.length) return html;
  const rules = calls.concat(fonts.map((f) => `@font-face { font-family: ${quoted(f.family)}; font-weight: ${f.weight}; font-style: ${f.style}; src: url(data:${MIME[f.format]};base64,${toBase64(f.data)}) format("${f.format}");${f.unicodeRange ? ` unicode-range: ${f.unicodeRange};` : ''}${f.sizeAdjust ? ` size-adjust: ${+(f.sizeAdjust * 100).toFixed(4)}%;` : ''} }`));
  const block = FONTS_START + rules.join('\n') + '</style>';
  const end = html.search(/<\/head\s*>/i);
  return end >= 0 ? html.slice(0, end) + block + html.slice(end) : block + html;
}

export interface SaveServices {
  /** The checkpoints of the layout at rest of this very content, and the tables another program would cut. May throw: the file is saved without them. */
  layout(input: { html: string }): Uint8Array | Laid;
  /** The renderer, as HTML to put in the part. Missing: none. */
  selfLayoutPart?(): string;
  /** The app's fonts, to choose from what the file must carry. Missing: the fonts are the caller's. */
  fonts?: FontSource;
  // The content handed to `layout` already has the embedded fonts.
}

export interface SaveResult {
  html: string;
  /** What went wrong and did not stop the save (a layout that threw), with counts. */
  report: Map<string, number>;
  checkpoints?: Uint8Array;
  /** What the writer chose of the app's fonts. */
  chosen?: FontChoice;
}

const B64 = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';
const CODES = new Uint8Array([...B64].map((c) => c.charCodeAt(0)));

export function toBase64(bytes: Uint8Array): string {
  const n = bytes.length, out = new Uint8Array(Math.ceil(n / 3) * 4), at = (x: number) => CODES[x & 63];
  let o = 0;
  for (let i = 0; i < n; i += 3) {
    const a = bytes[i], b = i + 1 < n ? bytes[i + 1] : 0, c = i + 2 < n ? bytes[i + 2] : 0;
    out[o++] = at(a >> 2); out[o++] = at((a << 4) | (b >> 4)); out[o++] = at((b << 2) | (c >> 6)); out[o++] = at(c);
  }
  // The letters over what is not there.
  for (let k = 0; k < (3 - (n % 3)) % 3; k++) out[o - 1 - k] = 61;
  const text = new TextDecoder().decode(out);
  // Past what a text can hold Chromium gives an empty one: a picture would be lost with no word.
  if (text.length !== out.length) throw new RangeError('too long for a text');
  return text;
}

export function fromBase64(s: string): Uint8Array {
  const clean = s.replace(/[^A-Za-z0-9+/]/g, '');
  const out = new Uint8Array(Math.floor((clean.length * 3) / 4));
  let o = 0;
  for (let i = 0; i < clean.length; i += 4) {
    const n = (B64.indexOf(clean[i]) << 18) | (B64.indexOf(clean[i + 1]) << 12) | ((B64.indexOf(clean[i + 2] ?? 'A') & 63) << 6) | (B64.indexOf(clean[i + 3] ?? 'A') & 63);
    out[o++] = n >> 16;
    if (i + 2 < clean.length) out[o++] = (n >> 8) & 255;
    if (i + 3 < clean.length) out[o++] = n & 255;
  }
  return out.subarray(0, o);
}

/** Whether a part may be in it: most of what is written here has none, and is not parsed to tell. */
const marked = (html: string) => /data-pagehtml-renderer|x-pagehtml-/.test(html);

/**
 * The file without its part, as the content was written. Where what is of the part is not sure
 * (there are two, or something of the document is in one) only its pieces and the parts with
 * nothing else in them go, and all else stays.
 */
export function withoutPart(html: string): string {
  if (!marked(html)) return html;
  const s = structureOf(parse(html, { sourceCodeLocationInfo: true })), cut: [number, number, string][] = [];
  for (const n of s.nodes) if (n.sourceCodeLocation) cut.push([n.sourceCodeLocation.startOffset, n.sourceCodeLocation.endOffset, '']);
  for (const n of s.opened) { const at = n.sourceCodeLocation?.startTag; if (at) cut.push([at.startOffset, at.endOffset, html.slice(at.startOffset, at.endOffset).replace(/\s(?:data-pagehtml-renderer|hidden)(?:\s*=\s*(?:"[^"]*"|'[^']*'|[^\s>]*))?(?=[\s/>])/gi, '')]); }
  let out = '', from = 0;
  // A piece in a part goes with it.
  for (const [a, b, now] of cut.sort((x, y) => x[0] - y[0])) { if (a < from) continue; out += html.slice(from, a) + now; from = b; }
  return out + html.slice(from);
}

/** The checkpoints a file carries, if it has a part with them. */
export function checkpointsOf(html: string): Uint8Array | undefined {
  const text = marked(html) ? pieceText(structureOf(parse(html)), 'checkpoints') : undefined;
  return text === undefined ? undefined : fromBase64(text);
}

export interface Writer {
  write(input: SaveInput): SaveResult;
  /** The first half: the content with its fonts, from the document as it is now. What is left needs only this. */
  content(input: SaveInput): SaveResult;
  /** The second half: the content and its part. `checkpoints`: of its layout; missing when that failed. */
  complete(content: SaveResult, laid: Uint8Array | Laid | undefined): SaveResult;
}

/** A writer, made once by the app or the converter with its layout and renderer. */
export function createWriter(services: SaveServices): Writer {
  const w: Writer = {
    content(input: SaveInput): SaveResult {
      const report = new Map<string, number>();
      // Step 1: the fonts the file will carry; the layout sees them as the file has them.
      let plain = '', s: Structure | undefined;
      const own = input.doc && treeOf(input.doc);
      if (input.doc) {
        s = own?.root ? structureOf(own.root) : undefined;
        plain = s ? asContent(s, () => writeDoc(input.doc!)) : writeDoc(input.doc);
      } else if (input.html) {
        plain = withoutPart(input.html);
        const root = parse(input.html), of = structureOf(root);
        // Whoever hands in HTML may leave the declaration to its reader; one that is wrong is put right.
        if (of.declared.length) s = of; else if (of.part !== 'none') s = { ...of, editionFaults: [] };
        // Written from the tree, where a part that has no end has one.
        if (s && (s.editionFaults.length || s.part === 'doubt')) plain = asContent(s, () => serialize(root));
      }
      // What is written is another file than the one that was read: it says what was put right in it.
      for (const f of s ? unsettled(s) : []) report.set(`put right in this copy: ${f}`, 1);
      plain = withoutPrint(plain);
      let fonts = input.fonts, chosen: FontChoice | undefined;
      if (!fonts && services.fonts) {
        // From the document as the editor has it, or as the converter's file reads.
        let doc = input.doc, tree = own;
        if (!doc) { const r = readHtml(plain); doc = new Doc(r.blocks); tree = r.tree; }
        const its = ownFonts(tree);
        const choice = (chosen = chooseFonts(doc, services.fonts, its, tree?.page, input.to));
        for (const [k, n] of choice.report) report.set(k, (report.get(k) ?? 0) + n);
        // A WOFF2 the file embeds itself is read by no renderer without Brotli: a copy as WOFF
        // after it, with the same descriptors, is the one that counts (the last defined wins).
        const readable = services.fonts.forEmbedding ? its.filter((f) => f.format === 'woff2').map((f) => services.fonts!.forEmbedding!(f)) : [];
        fonts = [...readable, ...choice.fonts];
      }
      return { html: fonts ? withFonts(plain, fonts) : plain, report, ...(chosen ? { chosen } : {}) };
    },
    write(input: SaveInput): SaveResult {
      const content = w.content(input);
      // A bug in the layout must not keep anyone from saving what they wrote.
      let laid: Uint8Array | Laid | undefined;
      try {
        laid = services.layout({ html: content.html });
      } catch { /* complete() reports it. */ }
      return w.complete(content, laid);
    },
    complete({ html: written, report, chosen }, laid) {
      const { checkpoints, tables } = laid instanceof Uint8Array ? { checkpoints: laid, tables: undefined } : (laid ?? { checkpoints: undefined, tables: undefined });
      const content = tables?.length ? withPrint(written, tables) : written;
      if (!checkpoints) report.set('layout failed: saved without checkpoints', 1);
      const parts: string[] = [];
      if (checkpoints) parts.push(`<script type="${CHECKPOINTS_TYPE}">${toBase64(checkpoints)}</script>`);
      if (services.selfLayoutPart) parts.push(services.selfLayoutPart());
      if (!parts.length) return { html: content, report, chosen };
      const part = PART_START + parts.join('') + PART_END;
      const end = content.search(/<\/body\s*>/i);
      const html = end >= 0 ? content.slice(0, end) + part + content.slice(end) : content + part;
      return { html, report, checkpoints, chosen };
    },
  };
  return w;
}
