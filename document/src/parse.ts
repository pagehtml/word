// Reading HTML text: parse5 parses it the way a browser does (the HTML standard's tree
// construction, with its repairs), and html.ts reads the tree.
import { parse, Parser } from 'parse5';
import { BASE_CSS } from './style';
import type { Steps } from './steps';
import { fragmentOf, readTree, readTreeSteps, type Fragment, type HtmlNode, type ReadOptions, type ReadResult } from './html';

/**
 * Read a profile document. `extraCss` is added after the document's own <style> (a book
 * preset, say).
 */
export function readHtml(html: string, extraCss: string[] = [], o?: ReadOptions): ReadResult {
  const doc = parse(html) as unknown as HtmlNode;
  notTooDeep(doc);
  return readTree(topOf(doc), extraCss, undefined, o);
}
const topOf = (doc: HtmlNode) => (doc.childNodes ?? []).find((n) => n.tagName === 'html') ?? doc;

/** The same in steps (steps.ts), for a file opened with someone waiting at the window. */
export function* readHtmlSteps(html: string, extraCss: string[] = [], o?: ReadOptions): Steps<ReadResult> {
  const parser = new Parser();
  for (let i = 0; i < html.length; i += CHUNK) { parser.tokenizer.write(html.slice(i, i + CHUNK), i + CHUNK >= html.length); yield; }
  if (!html) parser.tokenizer.write('', true);
  notTooDeep(parser.document as unknown as HtmlNode);
  return yield* readTreeSteps(topOf(parser.document as unknown as HtmlNode), extraCss, undefined, o);
}
const CHUNK = 1 << 16;

/** Why a file is not read, in words for whoever opened it. With a `code`, the text of the interface by that name says it, and the message is only for a program. */
export class FileError extends Error { readonly ours = true; constructor(message: string, readonly code?: 'open.too-deep' | 'open.has-code') { super(message); } }

/** How deep elements may stand in one another: as deep as Chrome builds them. The reader goes down by calling itself, and deeper would end it in the middle. */
const DEEPEST = 512;
function notTooDeep(doc: HtmlNode) {
  let row: HtmlNode[] = [doc];
  for (let deep = 0; row.length; deep++) {
    if (deep > DEEPEST) throw new FileError(`elements are nested more than ${DEEPEST} levels deep`, 'open.too-deep');
    const next: HtmlNode[] = [];
    for (const n of row) for (const c of n.childNodes ?? []) if (c.childNodes?.length) next.push(c);
    row = next;
  }
}

/**
 * Pasted HTML → blocks, by the same reading as a file. What is outside the format is in
 * the report. HTML from Word's clipboard is meant to come through the converter first.
 */
export function readFragment(html: string, css: string[] = []): Fragment {
  // What our files say first is meant of what comes from outside too.
  return fragmentOf(readHtml(`<style>${BASE_CSS}</style>${html}`, css));
}
