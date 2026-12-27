// Fields to fill: text inside a paragraph that says what it is for. It is
// text and not an <input>, so that it runs over lines and pages, and is formatted, as any other.
import type { Block, Doc, InlineStyle, Wrap } from './model';

export type FormKind = 'text' | 'choice' | 'list' | 'date';
/** `choice` is a list that also takes other words; `list` takes one of its own alone. */
export interface FormField {
  id: string;
  kind: FormKind;
  label: string;
  /** What stands in it until it is filled. */
  hint: string;
  options: string[];
  empty: boolean;
}
export interface FormPlace { field: FormField; block: number; start: number; end: number; text: string }

const value = (w: Wrap, name: string) => w.attrs.find((a) => a.name === name)?.value;
/** A JSON array of strings; undefined: not that. */
export function optionsIn(v: string): string[] | undefined { try { const l: unknown = JSON.parse(v); return Array.isArray(l) && l.every((o) => typeof o === 'string') ? l : undefined; } catch { return undefined; } }
const isForm = (w: Wrap) => w.tag === 'span' && value(w, 'data-pagehtml-field') !== undefined && /^(textbox|combobox)$/.test(value(w, 'role') ?? '');

const read = (w: Wrap): FormField => ({
  id: value(w, 'data-pagehtml-field')!, label: value(w, 'aria-label') ?? '', hint: value(w, 'aria-placeholder') ?? '', empty: value(w, 'data-pagehtml-field-empty') === 'true',
  kind: value(w, 'role') === 'combobox' ? (value(w, 'aria-readonly') === 'true' ? 'list' : 'choice') : value(w, 'data-pagehtml-field-type') === 'date' ? 'date' : 'text',
  options: optionsIn(value(w, 'data-pagehtml-field-options') ?? '') ?? [],
});
/** The field a text is in, when it is in one. */
export const formOf = (s: InlineStyle | undefined): FormField | null => { const w = s?.wrap?.find(isForm); return w ? read(w) : null; };

/** The attributes that say a field, in the order they are written in. */
export function formAttrs(f: FormField): [string, string][] {
  const list = f.kind === 'choice' || f.kind === 'list';
  return [['role', list ? 'combobox' : 'textbox'], ['data-pagehtml-field', f.id], ...(f.kind === 'date' ? [['data-pagehtml-field-type', 'date']] : []), ...(f.kind === 'list' ? [['aria-readonly', 'true']] : []), ...(f.label ? [['aria-label', f.label]] : []),
    ...(list ? [['data-pagehtml-field-options', JSON.stringify(f.options)]] : []), ...(f.hint ? [['aria-placeholder', f.hint]] : []), ...(f.empty ? [['data-pagehtml-field-empty', 'true']] : [])] as [string, string][];
}
export const formWrap = (f: FormField): Wrap => ({ tag: 'span', attrs: formAttrs(f).map(([name, v]) => ({ name, value: v })) });
/** The same look, in a field that says otherwise, or in none. */
export function withForm(doc: Doc, s: InlineStyle, f: FormField | null): InlineStyle {
  const at = s.wrap?.findIndex(isForm) ?? -1;
  if (at < 0 && !f) return s;
  const wrap = [...(s.wrap ?? [])];
  if (at < 0) wrap.push(formWrap(f!)); else wrap.splice(at, 1, ...(f ? [formWrap(f)] : []));
  return doc.style({ ...s, wrap });
}

/** The fields of a paragraph, each from end to end. */
export function formsIn(b: Block): FormPlace[] {
  const out: FormPlace[] = [];
  for (const r of b.runs ?? []) {
    const field = r.end > r.start ? formOf(r.style) : null, last = out[out.length - 1];
    if (!field) continue;
    if (last && last.field.id === field.id && last.end === r.start) { last.end = r.end; if (!field.empty) last.field.empty = false; last.text = b.text.slice(last.start, r.end); } else out.push({ field, block: b.id, start: r.start, end: r.end, text: b.text.slice(r.start, r.end) });
  }
  return out;
}
export const formsOf = (doc: Doc): FormPlace[] => doc.blocks.flatMap(formsIn);
export function newFieldId(doc: Doc): string {
  const used = new Set(formsOf(doc).map((f) => f.field.id));
  for (let n = 1; ; n++) if (!used.has(`field-${n}`)) return `field-${n}`;
}
