// Tracked changes and comments of a Word file. Every run in one gets its number
// (`w:chg`), which goes with it through all that is done to the run, and the elements that
// stand around its text in the file come from that number. Text that was taken out becomes
// text like any other, inside `del`.
import { commentsHtml, type Comment } from '../../document/src/review';
import { plainLines, saidLink, saidText, tidyLine, type SaidLine, type SaidRun } from '../../document/src/said';
import { PARA } from './xml';
import { decode } from './inspect';

export interface Who { author: string; time: string; /** The name both halves of a move have. */ move?: string }
interface Mark { ins?: Who; del?: Who; comments: string[] }
/** The properties a run or a paragraph had before a change of its look. */
export interface Former extends Who { props: string }

const attr = (tag: string, name: string) => decode(tag.match(new RegExp(` ${name}="([^"]*)"`))?.[1] ?? '');
export const who = (tag: string): Who => ({ author: attr(tag, 'w:author').trim(), time: timeOf(attr(tag, 'w:date')) });
// Word writes the hour on the wall and calls it UTC; a file with another hour in it says so itself.
const timeOf = (t: string) => (/^\d{4}-\d\d-\d\dT\d\d:\d\d(:\d\d)?/.test(t) && !/^1601/.test(t) ? t : '');
const esc = (t: string) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const SHOWN = /<w:t[ >]|<w:tab\/>|<w:br\b|<w:drawing|<w:pict|<w:object|<w:(?:foot|end)noteReference\b|<w:boxed|<w:delText[ >]|<w:sym /;

/** A comment on no text is a bookmark on the way through mammoth. */
const POINT_NAME = 'pp-said-';

export class Review {
  private marks: Mark[] = [];
  private keys = new Map<string, number>();
  /** Word's comments by its own id, those that answer others inside them. */
  private notes = new Map<string, Comment>();
  private used = new Map<string, string>();
  changes = 0;
  /** The moves of the file, by Word's names. */
  private moves = new Map<string, string>();
  private formers: Former[] = [];
  private ends: (Who & { kind: 'ins' | 'del' })[] = [];
  /** Comments whose text could not be found. */
  lost = 0;

  /** `rels`: of the comments' own part, for the links in them; `numbering`: for their lists. */
  constructor(comments: string | undefined, extended: string | undefined, rels = '', numbering = '') {
    if (!comments) return;
    const links = new Map([...rels.matchAll(/<Relationship [^>]*>/g)].map((m) => [attr(m[0], 'Id'), attr(m[0], 'Target')]));
    const lists = new Map([...numbering.matchAll(/<w:num [^>]*w:numId="(\d+)"[^>]*>[\s\S]*?<w:abstractNumId w:val="(\d+)"/g)].map((m) => [m[1], m[2]]));
    const bullets = new Set([...numbering.matchAll(/<w:abstractNum [^>]*w:abstractNumId="(\d+)"[^>]*>([\s\S]*?)<\/w:abstractNum>/g)].filter((m) => /<w:numFmt w:val="bullet"/.exec(m[2].split('</w:lvl>')[0])).map((m) => m[1]));
    const lineOf = (p: string): SaidLine => {
      const runs: SaidRun[] = [], num = attr(p.match(/<w:numId [^>]*>/)?.[0] ?? '', 'w:val'), on = (pr: string, k: string) => { const t = pr.match(new RegExp(`<w:${k}(?: [^>]*)?/>`))?.[0]; return t !== undefined && !/w:val="(?:0|false|off|none)"/.test(t); };
      let href: string | undefined;
      for (const m of p.matchAll(/<w:hyperlink [^>]*>|<\/w:hyperlink>|<w:r(?: [^>]*)?>([\s\S]*?)<\/w:r>/g)) {
        if (m[1] === undefined) { href = m[0][1] === '/' ? undefined : saidLink(links.get(attr(m[0], 'r:id'))); continue; }
        const pr = m[1].match(/<w:rPr>[\s\S]*?<\/w:rPr>/)?.[0] ?? '', text = decode([...m[1].matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>|<w:(tab|br|cr)\b[^>]*>/g)].map((t) => t[1] ?? ' ').join(''));
        if (text) runs.push({ text, ...(on(pr, 'b') || on(pr, 'bCs') ? { bold: true as const } : {}), ...(on(pr, 'i') || on(pr, 'iCs') ? { italic: true as const } : {}), ...(href ? { href } : on(pr, 'u') ? { underline: true as const } : {}) });
      }
      return tidyLine({ runs, ...(num && num !== '0' ? { list: bullets.has(lists.get(num) ?? '') ? 'ul' as const : 'ol' as const } : {}) });
    };
    const by = new Map<string, Comment>(), up = new Map<string, string>(), done = new Set<string>(), paras: [Comment, string][] = [];
    for (const m of (extended ?? '').matchAll(/<w15:commentEx [^>]*>/g)) {
      const id = attr(m[0], 'w15:paraId'), parent = attr(m[0], 'w15:paraIdParent');
      if (parent) up.set(id, parent);
      if (/^(1|true|on)$/.test(attr(m[0], 'w15:done'))) done.add(id);
    }
    for (const m of comments.matchAll(/(<w:comment [^>]*>)([\s\S]*?)<\/w:comment>/g)) {
      const lines: SaidLine[] = [];
      let last = '';
      for (const p of m[2].matchAll(PARA)) {
        last = attr(p[0].match(/^<w:p[^>]*>/)![0], 'w14:paraId') || last;
        lines.push(lineOf(p[0]));
      }
      while (lines.length && !lines[0].runs.length) lines.shift();
      while (lines.length && !lines[lines.length - 1].runs.length) lines.pop();
      const c: Comment = { id: attr(m[1], 'w:id'), ...who(m[1]), text: saidText(lines), ...(plainLines(lines) ? {} : { lines }), replies: [] };
      this.notes.set(c.id, c);
      if (last) { by.set(last, c); paras.push([c, last]); if (done.has(last)) c.done = true; }
    }
    for (const [c, id] of paras) {
      let top = up.get(id);
      while (top !== undefined && up.has(top)) top = up.get(top);
      const to = top === undefined ? undefined : by.get(top);
      if (!to || to === c) continue;
      to.replies.push({ author: c.author, time: c.time, text: c.text, ...(c.lines ? { lines: c.lines } : {}) });
      this.notes.delete(c.id);
    }
  }

  private key(m: Mark): number {
    const text = JSON.stringify([m.ins, m.del, m.comments]);
    let k = this.keys.get(text);
    if (k === undefined) { k = this.marks.length; this.keys.set(text, k); this.marks.push(m); }
    return k;
  }

  /**
   * A part with the look before each change of it kept aside, and its number in its place (`w:was`),
   * and with the end of a paragraph that was put in or taken out told by a number too (`w:end`).
   */
  looks(xml: string): string {
    if (!/<w:(?:[rp]PrChange|sectPrChange|ins|del|moveFrom|moveTo)[ >]/.test(xml)) return xml;
    const keep = (tag: string, props: string) => { this.formers.push({ ...who(tag), props }); return `<w:was w:k="${this.formers.length - 1}"/>`; };
    return xml
      // A row that came or went: its table says so (tables.ts). mammoth would leave out one that went.
      .replace(/<w:trPr>(?:<w:trPrChange[ >][\s\S]*?<\/w:trPrChange>|[\s\S])*?<\/w:trPr>/g, (pr) => pr.replace(/<w:(ins|del) /g, '<w:row$1 '))
      .replace(/<w:sectPrChange [\s\S]*?<\/w:sectPrChange>/g, '')
      .replace(/(<w:pPrChange [^>]*>)([\s\S]*?)<\/w:pPrChange>/g, (_all, tag: string, props: string) => keep(tag, /^\s*<w:pPr>/.test(props) ? props : '<w:pPr></w:pPr>'))
      .replace(/<w:pPr>[\s\S]*?<\/w:pPr>/g, (ppr) => ppr
        .replace(/<w:rPrChange [\s\S]*?<\/w:rPrChange>/g, '')
        .replace(/<w:rPr>((?:<w:(?:ins|del|moveFrom|moveTo) [^>]*\/>)+)/, (_all, tags: string) => {
          // One put in and taken out again is out.
          const all = [...tags.matchAll(/<w:(ins|del|moveFrom|moveTo) [^>]*>/g)].map((m) => ({ kind: m[1] === 'ins' || m[1] === 'moveTo' ? 'ins' as const : 'del' as const, ...who(m[0]) }));
          this.changes++;
          this.ends.push(all.find((e) => e.kind === 'del') ?? all[0]);
          return `<w:rPr><w:end w:k="${this.ends.length - 1}"/>`;
        }))
      .replace(/(<w:rPrChange [^>]*>)([\s\S]*?)<\/w:rPrChange>/g, (_all, tag: string, props: string) => keep(tag, /^\s*<w:rPr>/.test(props) ? props : '<w:rPr></w:rPr>'));
  }
  /** What is in the properties of a run or a paragraph of the look it had. */
  former(props: string): Former | undefined { const k = props.match(/<w:was w:k="(\d+)"\/>/)?.[1]; return k === undefined ? undefined : this.formers[+k]; }
  /** The end of the paragraph, when it was put in or taken out, as its element says it. */
  endOf(ppr: string): string {
    const k = ppr.match(/<w:end w:k="(\d+)"\/>/)?.[1], e = k === undefined ? undefined : this.ends[+k];
    return e ? ` data-pagehtml-end="${e.kind}"${e.author ? ` data-pagehtml-end-author="${esc(e.author)}"` : ''}${e.time ? ` data-pagehtml-end-time="${esc(e.time)}"` : ''}` : '';
  }

  /** A part with every run in a change or a comment told so, and the changes themselves out of it. */
  mark(xml: string): string {
    if (!/<w:(?:ins|del|moveFrom|moveTo|commentRangeStart|commentReference)[ >]/.test(xml)) return xml;
    const open: { kind: 'ins' | 'del'; who: Who }[] = [], said = new Set<string>();
    // The comments that stand around something: any other has only a place.
    const shown = new Set<string>();
    const moves = new Map<string, string>();
    const parts: (string | { run: string; comments: Set<string>; ins?: Who; del?: Who })[] = [];
    let at = 0;
    for (const m of xml.matchAll(/<w:(ins|del|moveFrom|moveTo)(?: [^>]*?)?(\/?)>|<\/w:(?:ins|del|moveFrom|moveTo)>|<w:commentRange(Start|End) [^>]*>|<w:move(?:From|To)Range(?:Start|End) [^>]*>|<w:commentReference [^>]*>|<w:r(?: [^>]*)?>([\s\S]*?)<\/w:r>|<w:p[ >]/g)) {
      const t = m[0], from = m.index!;
      if (m[2]) continue;
      parts.push(xml.slice(at, from));
      at = from + t.length;
      if (t.startsWith('<w:move') && !m[1]) {
        const id = attr(t, 'w:id'), name = attr(t, 'w:name');
        if (t.includes('RangeEnd')) moves.delete(id); else { if (!this.moves.has(name)) this.moves.set(name, `m${this.moves.size + 1}`); moves.set(id, this.moves.get(name)!); }
        continue;
      }
      if (t.startsWith('<w:p')) { parts.push(t); continue; }
      if (m[1]) { this.changes++; open.push({ kind: m[1] === 'ins' || m[1] === 'moveTo' ? 'ins' : 'del', who: { ...who(t), ...(m[1].startsWith('move') && moves.size ? { move: [...moves.values()].pop() } : {}) } }); continue; }
      if (t.startsWith('</')) { open.pop(); continue; }
      if (m[3]) { const id = attr(t, 'w:id'); if (m[3] === 'Start') said.add(id); else said.delete(id); continue; }
      if (t.startsWith('<w:r')) {
        const ref = t.match(/<w:commentReference [^>]*>/)?.[0], id = ref && attr(ref, 'w:id');
        if (id !== undefined && this.notes.has(id) && !shown.has(id)) { const n = 80000 + this.points.push(id); parts.push(`<w:bookmarkStart w:id="${n}" w:name="${POINT_NAME}${this.points.length}"/><w:bookmarkEnd w:id="${n}"/>`); shown.add(id); }
        if (ref) { parts.push(t.replace(ref, '')); continue; }
        if (!SHOWN.test(t)) { parts.push(open.some((o) => o.kind === 'del') ? t.replace(/delInstrText/g, 'instrText') : t); continue; }
        const comments = new Set([...said].filter((x) => this.notes.has(x)));
        for (const x of comments) shown.add(x);
        const run = { run: t, comments, ins: open.filter((o) => o.kind === 'ins').pop()?.who, del: open.filter((o) => o.kind === 'del').pop()?.who };
        parts.push(run);
      }
    }
    parts.push(xml.slice(at));
    const order = [...this.notes.keys()];
    return parts.map((p) => {
      if (typeof p === 'string') return p;
      if (!p.comments.size && !p.ins && !p.del) return p.run;
      // A box that was taken out is out with what is in it.
      if (p.del && /<w:boxed/.test(p.run)) return '';
      const k = this.key({ ins: p.ins, del: p.del, comments: order.filter((x) => p.comments.has(x)) });
      const run = p.del ? p.run.replace(/<(\/?)w:delText/g, '<$1w:t') : p.run;
      return /^<w:r(?: [^>]*)?>\s*<w:rPr>/.test(run) ? run.replace(/<w:rPr>/, `<w:rPr><w:chg w:k="${k}"/>`) : run.replace(/<w:rPr\s*\/>/, '').replace(/^<w:r(?: [^>]*)?>/, (r) => `${r}<w:rPr><w:chg w:k="${k}"/></w:rPr>`);
    }).join('');
  }

  private points: string[] = [];
  private nameOf(c: string) { if (!this.used.has(c)) this.used.set(c, `comment-${this.used.size + 1}`); return this.used.get(c)!; }
  /** The comments on a place alone: a bookmark until now. */
  placed(html: string): string { return html.replace(new RegExp(`<a id="[^"]*?${POINT_NAME}(\\d+)"></a>`, 'g'), (_all, k: string) => `<span aria-details="${this.nameOf(this.points[+k - 1])}"></span>`); }

  /** The elements around the text of a run with this number. */
  open(k: number): string {
    const m = this.marks[k], at = (w: Who, kind: string) => `<${kind}${w.author ? ` data-pagehtml-author="${esc(w.author)}"` : ''}${w.time ? ` datetime="${esc(w.time)}"` : ''}${w.move ? ` data-pagehtml-move="${w.move}"` : ''}>`;
    const ids = m.comments.map((c) => this.nameOf(c));
    return `${ids.length ? `<span aria-details="${ids.join(' ')}">` : ''}${m.ins ? at(m.ins, 'ins') : ''}${m.del ? at(m.del, 'del') : ''}`;
  }
  close(k: number): string { const m = this.marks[k]; return `${m.del ? '</del>' : ''}${m.ins ? '</ins>' : ''}${m.comments.length ? '</span>' : ''}`; }

  /** The comments, for the end of the text: those of text that is in it. */
  html(body: string): string {
    const out = [...this.used].filter(([, id]) => new RegExp(`aria-details="(?:[^"]* )?${id}[ "]`).test(body)).map(([word, id]) => ({ ...this.notes.get(word)!, id }));
    this.lost = this.notes.size - out.length;
    this.kept = out.length;
    return commentsHtml(out);
  }
  kept = 0;
}

/** What a change of the look says, as attributes: `css` what was, `rest` what is no declaration. */
export const wasAttr = (f: Former, css: string, rest: Record<string, string | undefined> = {}) =>
  ` data-pagehtml-was="${esc(css)}"${Object.entries(rest).map(([k, v]) => (v === undefined ? '' : ` data-pagehtml-was-${k}="${esc(v)}"`)).join('')}${f.author ? ` data-pagehtml-author="${esc(f.author)}"` : ''}${f.time ? ` data-pagehtml-time="${esc(f.time)}"` : ''}`;
