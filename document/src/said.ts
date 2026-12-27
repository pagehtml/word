// What is written in a reviewer's comment: lines, some of them items of a list, with bold,
// italic and underlined text and links. Nothing else of a document has a place in it.

export interface SaidRun { text: string; bold?: true; italic?: true; underline?: true; href?: string }
export interface SaidLine { runs: SaidRun[]; list?: 'ul' | 'ol' }

/** An element as a parser of ours or a browser's gives it, seen alike. */
export interface SaidNode { tag: string; attr(name: string): string | undefined; children: (SaidNode | string)[] }

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/\u00a0/g, '&nbsp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
/** A link in a comment goes out of the document, and nowhere else. */
export const saidLink = (href: string | undefined): string | undefined => { const h = href?.trim(); return h && /^(https?|mailto|tel):/i.test(h) ? h : undefined; };
const sameLook = (a: SaidRun, b: SaidRun) => a.bold === b.bold && a.italic === b.italic && a.underline === b.underline && a.href === b.href;

/** White space is one space, none at the ends, and neighbours that look alike are one. */
export function tidyLine(line: SaidLine): SaidLine {
  const runs: SaidRun[] = [];
  let space = true;
  for (const r of line.runs) {
    let text = '';
    for (const ch of r.text) { const s = /[ \t\n\r\f]/.test(ch); if (s && space) continue; text += s ? ' ' : ch; space = s; }
    if (!text) continue;
    const last = runs[runs.length - 1];
    if (last && sameLook(last, r)) last.text += text; else runs.push({ ...r, text });
  }
  const last = runs[runs.length - 1];
  if (last?.text.endsWith(' ')) { last.text = last.text.slice(0, -1); if (!last.text) runs.pop(); }
  return { runs, ...(line.list ? { list: line.list } : {}) };
}

/** The lines of a comment from its elements. Any other element is what is in it. */
export function saidLines(children: (SaidNode | string)[]): SaidLine[] {
  const out: SaidLine[] = [];
  let open: SaidLine | null = null;
  const line = (list?: SaidLine['list']) => { out.push(open = { runs: [], ...(list ? { list } : {}) }); return open; };
  const go = (nodes: (SaidNode | string)[], look: Omit<SaidRun, 'text'>, list?: SaidLine['list']) => {
    for (const [k, n] of nodes.entries()) {
      if (typeof n === 'string') { if (open || /\S/.test(n)) (open ?? line(list)).runs.push({ ...look, text: n }); continue; }
      // The last of a line opens none.
      if (n.tag === 'br') { if (k < nodes.length - 1) line(open?.list && list); continue; }
      if (/^(script|style|aside)$/.test(n.tag)) continue;
      const kind = n.tag === 'ul' || n.tag === 'ol' ? n.tag : list;
      if (/^(p|div|li|h[1-6])$/.test(n.tag)) { if (!(n.tag === 'p' && open?.list && !open.runs.length)) line(kind); go(n.children, look, kind); open = null; continue; }
      if (n.tag === 'ul' || n.tag === 'ol') { open = null; go(n.children, look, kind); open = null; continue; }
      const href = n.tag === 'a' ? saidLink(n.attr('href')) : undefined;
      go(n.children, { ...look, ...(/^(b|strong)$/.test(n.tag) ? { bold: true as const } : {}), ...(/^(i|em)$/.test(n.tag) ? { italic: true as const } : {}), ...(n.tag === 'u' ? { underline: true as const } : {}), ...(href ? { href } : {}) }, list);
    }
  };
  go(children, {});
  const all = out.map(tidyLine);
  while (all.length && !all[all.length - 1].runs.length) all.pop();
  while (all.length && !all[0].runs.length) all.shift();
  return all;
}

export const saidText = (lines: SaidLine[]): string => lines.map((l) => l.runs.map((r) => r.text).join('')).join('\n');
/** Only lines of plain text: their text says all there is. */
export const plainLines = (lines: SaidLine[]): boolean => lines.every((l) => !l.list && l.runs.every((r) => !r.bold && !r.italic && !r.underline && !r.href));
export const linesOfText = (text: string): SaidLine[] => text.split('\n').map((t) => ({ runs: t ? [{ text: t }] : [] }));

export function saidHtml(lines: SaidLine[]): string {
  const inline = (l: SaidLine) => l.runs.map((r) => {
    let t = esc(r.text);
    if (r.underline) t = `<u>${t}</u>`;
    if (r.italic) t = `<i>${t}</i>`;
    if (r.bold) t = `<b>${t}</b>`;
    return r.href ? `<a href="${esc(r.href)}">${t}</a>` : t;
  }).join('') || '<br>';
  let out = '', list: SaidLine['list'];
  for (const l of lines) {
    if (l.list !== list) { if (list) out += `</${list}>`; if (l.list) out += `<${l.list}>`; list = l.list; }
    out += l.list ? `<li>${inline(l)}</li>` : `<p>${inline(l)}</p>`;
  }
  return list ? `${out}</${list}>` : out;
}
