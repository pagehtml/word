// The number of a page as a leaf and its side (counter style `pagehtml-daf`), which Word counts by
// fields inside a field: the leaf from the page's number, and the side by whether it is even.
// Nothing in them is parted by a comma or a semicolon, which Word takes by the language of the
// computer, and the marks of the letters are gershayim, which end no string of a field.
import { RUN } from './xml';

/** `code`: PAGE, or PAGEREF and its bookmark. `run`: what stands in a run, with the look of the number around it. */
export function dafField(code: string, shown: string, run: (inner: string) => string): string {
  const mark = (k: string) => run(`<w:fldChar w:fldCharType="${k}"/>`), say = (t: string) => run(`<w:instrText xml:space="preserve">${t}</w:instrText>`);
  const field = (...inner: string[]) => mark('begin') + inner.join('') + mark('end');
  const page = (n: number) => mark('begin') + say(` ${code} \\* Arabic `) + mark('separate') + run(`<w:t>${n}</w:t>`) + mark('end');
  return mark('begin') + say(' QUOTE "')
    + field(say(' = INT(('), page(1), say(' + 1) / 2) \\* HEBREW1 ')) + say('\u00a0ע״')
    + field(say(' IF '), field(say(' = '), page(1), say(' / 2 - INT('), page(1), say(' / 2) ')), say(' = 0 ב א '))
    + say('" ') + mark('separate') + run(`<w:t>${shown}</w:t>`) + mark('end');
}

const WHOLE = /^\{QUOTE"\{=INT\(\(\{(PAGEREF([^\s\\{}]+?)|PAGE)(?:\\h)?\\\*Arabic\}\+1\)\/2\)\\\*HEBREW1\}ע״\{IF\{=\{\1(?:\\h)?\\\*Arabic\}\/2-INT\(\{\1(?:\\h)?\\\*Arabic\}\/2\)\}=0בא\}"\}$/i;

/** Such a field as one field of the page's number, in a form of our own (`\* DAF`): Word may have cut its runs again, and counted it. */
export function readDaf(xml: string): string {
  if (!/HEBREW1/i.test(xml) || !xml.includes('ע״')) return xml;
  const out: string[] = [];
  let from = 0, start = -1, code = '', shown = '', look = '';
  const open: boolean[] = [];
  for (const m of xml.matchAll(RUN)) {
    const rpr = /^\s*<w:rPr>[\s\S]*?<\/w:rPr>/.exec(m[1])?.[0] ?? '';
    for (const t of m[1].slice(rpr.length).matchAll(/<w:fldChar [^>]*w:fldCharType="(\w+)"[^>]*>|<w:instrText(?: [^>]*)?>([^<]*)<\/w:instrText>|<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)) {
      if (t[1] === 'begin') { if (!open.length) { start = m.index!; code = ''; shown = ''; look = rpr; } open.push(false); code += '{'; }
      else if (!open.length) continue;
      else if (t[1] === 'separate') open[open.length - 1] = true;
      else if (t[1] === 'end') {
        open.pop(); code += '}';
        const is = open.length ? null : WHOLE.exec(code.replace(/&quot;/g, '"').replace(/\s+/g, ''));
        if (is) {
          const run = (x: string) => `<w:r>${look}${x}</w:r>`;
          out.push(xml.slice(from, start), run('<w:fldChar w:fldCharType="begin"/>'), run(`<w:instrText xml:space="preserve"> ${is[2] ? `PAGEREF ${is[2]} \\h` : 'PAGE'} \\* DAF </w:instrText>`), run('<w:fldChar w:fldCharType="separate"/>'), run(`<w:t>${shown || 'א\u00a0ע״א'}</w:t>`), run('<w:fldChar w:fldCharType="end"/>'));
          from = m.index! + m[0].length;
        }
      } else if (t[2] !== undefined) { if (!open.some((x) => x)) code += t[2]; }
      else if (open.length === 1 && open[0]) shown += t[3];
    }
  }
  return out.length ? out.join('') + xml.slice(from) : xml;
}
