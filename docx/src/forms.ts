// Fields to fill. Word has two kinds: content controls (`w:sdt`), around
// runs, a paragraph or a cell, and the fields of its old forms. Both become text that says what it
// is for. Each run of one gets a number (`w:fld`), which goes with it as a tracked change's does.
import { formAttrs, type FormField, type FormKind } from '../../document/src/forms';
import { decode } from './inspect';
import { esc } from './look';

const attr = (t: string | undefined, name: string) => { const v = t && new RegExp(` ${name}="([^"]*)"`).exec(t)?.[1]; return v === undefined || v === '' ? undefined : decode(v); };
const words = (xml: string) => decode([...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((m) => m[1]).join(''));
/** Controls that hold what the document makes, or no text. */
const NOT_FILLED = /<w14:checkbox|<w:docPart(?:Obj|List)|<w:picture|<w:citation|<w:bibliography|<w:equation|<w:group|<w15:repeatingSection/;
const RUN = /<w:r(?: [^>]*)?>(?:(?!<\/w:r>)[\s\S])*<\/w:r>/g;

export class Forms {
  readonly list: FormField[] = [];
  /** Controls that hold more than one paragraph: what is in them stays, and is no field. */
  wide = 0;
  private ids = new Set<string>();

  private add(f: Omit<FormField, 'id'>, name: string | undefined): number {
    const plain = name?.trim().replace(/[|"<>&]/g, '');
    let id = plain && !this.ids.has(plain) ? plain : '';
    for (let n = 1; !id; n++) if (!this.ids.has(`field-${n}`)) id = `field-${n}`;
    this.ids.add(id);
    this.list.push({ ...f, id });
    return this.spans.push([formAttrs({ ...f, id })]) - 1;
  }
  private tag(xml: string, k: number): string {
    return xml.replace(RUN, (r) => {
      if (!/<w:t[ >]|<w:tab\/>|<w:br\/>|<w:drawing[ >]|<w:pict[ >]/.test(r)) return r;
      return /^<w:r(?: [^>]*)?>\s*<w:rPr>/.test(r) ? r.replace('<w:rPr>', `<w:rPr><w:fld w:k="${k}"/>`) : r.replace(/<w:rPr\s*\/>/, '').replace(/^<w:r(?: [^>]*)?>/, (o) => `${o}<w:rPr><w:fld w:k="${k}"/></w:rPr>`);
    });
  }

  /** What each number opens: a field to fill, or other marks (works.ts), each inside the one before. */
  private spans: [string, string][][][] = [];
  /** One more mark on a run, inside those it has. */
  mark1(run: string, attrs: [string, string][]): string {
    const has = /<w:fld w:k="(\d+)"\/>/.exec(run), own = has ? this.spans[+has[1]] : [], key = JSON.stringify([...own, attrs]);
    let k = this.spans.findIndex((s) => JSON.stringify(s) === key);
    if (k < 0) k = this.spans.push([...own, attrs]) - 1;
    return has ? run.replace(has[0], `<w:fld w:k="${k}"/>`) : this.tag(run, k);
  }

  mark(xml: string): string { return this.old(this.controls(xml)); }

  private controls(xml: string): string {
    // From the inside out: one inside another is the field, and the one around it is not.
    const out: string[] = [], open: { at: number; held: boolean }[] = [];
    let from = 0;
    for (const m of xml.matchAll(/<w:sdt>|<\/w:sdt>/g)) {
      out.push(xml.slice(from, m.index));
      from = m.index + m[0].length;
      if (m[0] === '<w:sdt>') { open.push({ at: out.length, held: false }); out.push(m[0]); continue; }
      const top = open.pop();
      if (!top) { out.push(m[0]); continue; }
      const whole = out.splice(top.at).join('') + m[0], pr = /<w:sdtPr>([\s\S]*?)<\/w:sdtPr>/.exec(whole)?.[1] ?? '';
      const filled = !NOT_FILLED.test(pr), body = whole.slice(whole.indexOf('<w:sdtContent>'));
      let made = whole;
      if (filled && !top.held) {
        const paras = (body.match(/<w:p[ >]/g) ?? []).length, text = words(body);
        if (paras > 1 || body.includes('<w:tbl>')) this.wide++;
        else if (text && !/<w:txbxContent|<m:oMath/.test(body)) {
          const kind: FormKind = pr.includes('<w:dropDownList') ? 'list' : pr.includes('<w:comboBox') ? 'choice' : pr.includes('<w:date') ? 'date' : 'text', empty = onOffOf(pr, 'showingPlcHdr') || !text.trim();
          const options = [...pr.matchAll(/<w:listItem [^>]*>/g)].filter((i) => attr(i[0], 'w:value') !== undefined).map((i) => (attr(i[0], 'w:displayText') ?? attr(i[0], 'w:value')!).replace(/\s*\|\s*/g, '/').trim()).filter(Boolean);
          const k = this.add({ kind: options.length || kind === 'date' ? kind : 'text', label: attr(/<w:alias [^>]*>/.exec(pr)?.[0], 'w:val') ?? '', hint: empty ? text : '', options, empty }, attr(/<w:tag [^>]*>/.exec(pr)?.[0], 'w:val'));
          made = whole.slice(0, whole.length - body.length) + this.tag(body, k);
        }
      }
      out.push(made);
      if (filled || top.held) for (const o of open) o.held = true;
    }
    out.push(xml.slice(from));
    return out.join('');
  }

  private old(xml: string): string {
    if (!/FORM(?:TEXT|DROPDOWN)/.test(xml)) return xml;
    return xml.replace(/<w:r(?: [^>]*)?>(?:(?!<\/w:r>)[\s\S])*<w:fldChar [^>]*w:fldCharType="begin"[^>]*>(?:(?!<w:fldChar |<\/w:p>)[\s\S])*?FORM(TEXT|DROPDOWN)\s*<\/w:instrText>(?:(?!<w:fldChar [^>]*w:fldCharType="(?:begin|end)"|<\/w:p>)[\s\S])*<w:fldChar [^>]*w:fldCharType="end"[^>]*>/g, (all: string, what: string) => {
      const data = /<w:ffData>([\s\S]*?)<\/w:ffData>/.exec(all)?.[1] ?? '', name = attr(/<w:name [^>]*>/.exec(data)?.[0], 'w:val'), label = attr(/<w:statusText [^>]*>/.exec(data)?.[0], 'w:val') ?? '';
      if (what === 'DROPDOWN') {
        const options = [...data.matchAll(/<w:listEntry [^>]*>/g)].map((e) => attr(e[0], 'w:val')?.replace(/\s*\|\s*/g, '/').trim() ?? '').filter(Boolean), n = +(attr(/<w:result [^>]*>/.exec(data)?.[0], 'w:val') ?? attr(/<w:default [^>]*>/.exec(data)?.[0], 'w:val') ?? 0);
        if (!options.length) return all;
        const k = this.add({ kind: 'list', label, hint: '', options, empty: false }, name), at = all.lastIndexOf('<w:r>') < 0 ? all.lastIndexOf('<w:r ') : Math.max(all.lastIndexOf('<w:r>'), all.lastIndexOf('<w:r ')), pr = /<w:rPr>[\s\S]*?<\/w:rPr>/.exec(all.slice(at))?.[0] ?? '';
        return `${all.slice(0, at)}${this.tag(`<w:r>${pr}<w:t xml:space="preserve">${esc(options[n] ?? options[0])}</w:t></w:r>`, k)}${all.slice(at)}`;
      }
      const cut = all.search(/<w:fldChar [^>]*w:fldCharType="separate"/);
      if (cut < 0) return all;
      const result = all.slice(cut), text = words(result);
      if (!text) return all;
      const empty = !text.trim(), k = this.add({ kind: 'text', label, hint: empty ? text : '', options: [], empty }, name);
      return all.slice(0, cut) + this.tag(result, k);
    });
  }

  open(k: number): string { return this.spans[k].map((s) => `<span${s.map(([n, v]) => ` ${n}="${esc(v)}"`).join('')}>`).join(''); }
  close(k: number): string { return '</span>'.repeat(this.spans[k].length); }
}
const onOffOf = (xml: string, name: string) => { const t = new RegExp(`<w:${name}(?: [^>]*)?/?>`).exec(xml)?.[0]; return !!t && !/w:val="(?:0|false|off)"/.test(t); };

/** The control a field of the document is in Word, but for what is in it. */
export function controlOf(f: FormField): string {
  const items = f.options.map((o, i) => `<w:listItem w:displayText="${esc(o)}" w:value="${esc(f.options.indexOf(o) === i ? o : `${o} ${i + 1}`)}"/>`).join('');
  const kind = f.kind === 'list' ? `<w:dropDownList>${items}</w:dropDownList>` : f.kind === 'choice' ? `<w:comboBox>${items}</w:comboBox>` : f.kind === 'date' ? '<w:date><w:dateFormat w:val="d/M/yyyy"/><w:lid w:val="he-IL"/><w:storeMappedDataAs w:val="dateTime"/><w:calendar w:val="gregorian"/></w:date>' : '';
  return `<w:sdtPr>${f.label ? `<w:alias w:val="${esc(f.label)}"/>` : ''}<w:tag w:val="${esc(f.id)}"/>${f.empty ? '<w:showingPlcHdr/>' : ''}${kind}</w:sdtPr>`;
}
