// mammoth writes a note as an item of a list at the end of the body, with a link back, and its
// call as a link. The format writes a footnote in place: an
// `<aside role="doc-footnote" id>` after the block of its first call, and the call an
// `<a role="doc-noteref">`. An endnote is a `<li id>` in the `<section role="doc-endnotes">` at the end. Both open with the number Word draws,
// which the call carries here as data-label.
import { ENDNOTES_CLOSE, ENDNOTES_OPEN } from '../../document/src/roles';

const VOID = new Set(['br', 'img', 'hr', 'meta', 'col', 'wbr', 'input', 'link', 'source']);

/** [start, end) of every element at the top level of `html`. */
export function topLevel(html: string): [number, number][] {
  const out: [number, number][] = [];
  const re = /<(\/?)([a-zA-Z][\w-]*)[^>]*?(\/?)>/g;
  let depth = 0, start = -1;
  for (let m; (m = re.exec(html)); ) {
    const tag = m[2].toLowerCase();
    if (m[1]) { depth--; if (depth === 0) out.push([start, re.lastIndex]); continue; }
    if (VOID.has(tag) || m[3]) { if (depth === 0) out.push([m.index, re.lastIndex]); continue; }
    if (depth === 0) start = m.index;
    depth++;
  }
  return out;
}

/** The end of the element that opens at `at` (just after its closing tag). */
export function elementEnd(html: string, at: number, tag: string): number {
  const re = new RegExp(`<(/?)${tag}\\b[^>]*>`, 'gi');
  re.lastIndex = at;
  let depth = 0;
  for (let m; (m = re.exec(html)); ) {
    depth += m[1] ? -1 : 1;
    if (depth === 0) return re.lastIndex;
  }
  return html.length;
}

export function notesInPlace(html: string): { html: string; notes: number } {
  // The notes, out of their list.
  const notes = new Map<string, string>();
  const liRe = /<li id="((?:foot|end)note-\d+)"[^>]*>/g;
  let rest = '';
  let from = 0;
  for (let m; (m = liRe.exec(html)); ) {
    const end = elementEnd(html, m.index, 'li');
    const back = m[1].replace('note-', 'note-ref-');
    const inner = html.slice(m.index + m[0].length, end - '</li>'.length);
    notes.set(m[1], inner.replace(new RegExp(`\\s*<a href="#${back}"[^>]*>.*?</a>`, 'g'), ''));
    rest += html.slice(from, m.index);
    from = end;
    liRe.lastIndex = end;
  }
  if (!notes.size) return { html, notes: 0 };
  // The list held notes alone, so what is left of it is empty, and stands last.
  rest = (rest + html.slice(from)).replace(/<ol[^>]*>\s*<\/ol>\s*$/, '');

  // The calls, and the block each note goes after.
  const blocks = topLevel(rest);
  const after = new Map<number, string[]>();
  const labels = new Map<string, string>();
  const plain = (x: string) => x.replace(/<[^>]*>/g, '').trim();
  const endnotes: string[] = [];
  let b = 0;
  for (const m of rest.matchAll(/<a href="#((?:foot|end)note-\d+)" id="(?:foot|end)note-ref-\d+"([^>]*)>(.*?)<\/a>/g)) {
    const id = m[1];
    if (!notes.has(id) || labels.has(id)) continue;
    while (b < blocks.length && blocks[b][1] <= m.index!) b++;
    const end = blocks[b]?.[1] ?? rest.length;
    const label = m[2].match(/ data-label="([^"]*)"/)?.[1] ?? m[3].replace(/<[^>]*>/g, '').replace(/^\[|\]$/g, '');
    labels.set(id, label);
    const inner = notes.get(id)!, typed = /^(?:\s*<(?!sup>)[^>]*>)*\s*<sup>([^<]*)<\/sup>/.exec(inner)?.[1].trim() === label;
    // The sign its writer chose is in it already, and so is a number that was typed where Word's own was taken out.
    const number = typed || (/ data-own=/.test(m[2]) && plain(inner).startsWith(label)) ? '' : `<sup>${label}</sup>${/^\s/.test(inner.replace(/<[^>]*>/g, '')) ? '' : ' '}`;
    // Its first paragraph or heading takes the number, in a quotation too, and a list or a table stands after a paragraph of the number alone.
    const first = /^(?:\s*<(?:blockquote|div)\b[^>]*>)*\s*<(?:p|h[1-6])\b[^>]*>/;
    const text = first.test(inner) ? inner.replace(first, (p) => p + number)
      : /^\s*<(?:[ou]l|table|div|blockquote)\b/.test(inner) ? (number && `<p>${number.trimEnd()}</p>`) + inner : `<p>${number}${inner}</p>`;
    if (id[0] === 'e') endnotes.push(`<li id="${id}">${text}</li>`);
    else (after.get(end) ?? after.set(end, []).get(end)!).push(`<aside role="doc-footnote" id="${id}">${text}</aside>`);
  }
  let out = '';
  let at = 0;
  for (const end of [...after.keys()].sort((x, y) => x - y)) { out += rest.slice(at, end) + after.get(end)!.join(''); at = end; }
  out += rest.slice(at) + (endnotes.length ? ENDNOTES_OPEN + endnotes.join('') + ENDNOTES_CLOSE : '');
  out = out.replace(/<a href="#((foot|end)note-\d+)" id="((?:foot|end)note-ref-\d+)"[^>]*>(.*?)<\/a>/g, (all, id: string, _kind: string, ref: string) =>
    (labels.has(id) ? `<a role="doc-noteref" href="#${id}" id="${ref}">${labels.get(id)}</a>` : all));
  return { html: out, notes: labels.size };
}
