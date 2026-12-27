// What a change of the look says of what was before it:
// `data-pagehtml-was` holds the declarations that were, of the properties that changed alone, and
// `data-pagehtml-was-class`, `data-pagehtml-was-lang`, `data-pagehtml-was-dir` and `data-pagehtml-was-tag` what the element had
// that is no declaration. Empty: it had none. On the element whose look changed; around text,
// a span that says nothing else.
import { parseDeclarations } from './css';
import type { BlockEnd } from './blockid';
import type { Wrap } from './model';

const ATTRS = ['class', 'lang', 'dir', 'tag'] as const;
export const UNSET = 'unset';
export const isWasAttr = (name: string) => name === 'data-pagehtml-was' || (name.startsWith('data-pagehtml-was-') && (ATTRS as readonly string[]).includes(name.slice(18)));
const BY = ['data-pagehtml-author', 'data-pagehtml-time'];
const get = (w: Pick<Wrap, 'attrs'>, name: string) => w.attrs.find((a) => a.name === name)?.value;

/** The declarations that were; `unset`: there was none. */
export interface Was { author: string; time: string; css: Map<string, string>; class?: string; lang?: string; dir?: string; tag?: string }
export function wasOf(w: Pick<Wrap, 'attrs'> | undefined): Was | undefined {
  if (!w?.attrs.some((a) => isWasAttr(a.name))) return undefined;
  const out: Was = { author: get(w, 'data-pagehtml-author') ?? '', time: get(w, 'data-pagehtml-time') ?? '', css: new Map(parseDeclarations(get(w, 'data-pagehtml-was') ?? '').map((d) => [d.property, d.value])) };
  for (const k of ATTRS) { const v = get(w, `data-pagehtml-was-${k}`); if (v !== undefined) out[k] = v; }
  return out;
}
export const saysNothing = (w: Was) => !w.css.size && ATTRS.every((k) => w[k] === undefined);
export const wasAttrs = (w: Was): Wrap['attrs'] => [
  { name: 'data-pagehtml-was', value: [...w.css].map(([p, v]) => `${p}: ${v}`).join('; ') },
  ...ATTRS.flatMap((k) => (w[k] === undefined ? [] : [{ name: `data-pagehtml-was-${k}`, value: w[k]! }])),
  ...(w.author ? [{ name: 'data-pagehtml-author', value: w.author }] : []), ...(w.time ? [{ name: 'data-pagehtml-time', value: w.time }] : []),
];

/** An element as it is, with nothing said of what it was: the change is accepted. */
export function withoutWas(w: Wrap): Wrap {
  return w.attrs.some((a) => isWasAttr(a.name)) ? { ...w, attrs: w.attrs.filter((a) => !isWasAttr(a.name) && !BY.includes(a.name)) } : w;
}
/** The element of a changed text as two: what is said of the change, and the element itself. */
export function splitWas(w: Wrap): Wrap[] {
  const mark: Wrap = { tag: 'span', attrs: w.attrs.filter((a) => isWasAttr(a.name) || BY.includes(a.name)) }, own = withoutWas(w);
  return own.tag === 'span' && !own.attrs.length ? [mark] : [mark, own];
}

/** A row or a cell of a table that was put in or taken out. */
export type Mark = BlockEnd;
const MARK = /^data-pagehtml-change(-author|-time)?$/;
export const isMarkAttr = (name: string) => MARK.test(name);
export function markOf(w: Pick<Wrap, 'attrs'> | undefined): Mark | undefined {
  const kind = w && get(w, 'data-pagehtml-change');
  return kind === 'ins' || kind === 'del' ? { kind, author: get(w!, 'data-pagehtml-change-author') ?? '', time: get(w!, 'data-pagehtml-change-time') ?? '' } : undefined;
}
export function withMark(w: Wrap, m?: Mark): Wrap {
  const attrs = w.attrs.filter((a) => !isMarkAttr(a.name));
  if (!m) return attrs.length === w.attrs.length ? w : { ...w, attrs };
  return { ...w, attrs: [...attrs, { name: 'data-pagehtml-change', value: m.kind }, ...(m.author ? [{ name: 'data-pagehtml-change-author', value: m.author }] : []), ...(m.time ? [{ name: 'data-pagehtml-change-time', value: m.time }] : [])] };
}

const styleOf = (w: Wrap) => new Map(parseDeclarations(get(w, 'style') ?? '').map((d) => [d.property, d.value + (d.important ? ' !important' : '')]));
/** The element as it was before the change: it is rejected. */
export function formerElement(w: Wrap): Wrap {
  const was = wasOf(w);
  if (!was) return w;
  const style = styleOf(w), own = withoutWas(w);
  for (const [p, v] of was.css) if (v === UNSET) style.delete(p); else style.set(p, v);
  let attrs = own.attrs;
  const put = (name: string, value: string | undefined) => { attrs = !value ? attrs.filter((a) => a.name !== name) : attrs.some((a) => a.name === name) ? attrs.map((a) => (a.name === name ? { ...a, value } : a)) : [...attrs, { name, value }]; };
  if (was.css.size) put('style', [...style].map(([p, v]) => `${p}: ${v}`).join('; '));
  for (const k of ['class', 'lang', 'dir'] as const) if (was[k] !== undefined) put(k, was[k]);
  return { ...own, tag: was.tag || own.tag, attrs };
}

/** `after`, an element that takes the place of `before`, with what changed between them said on it. Several changes are one, against what was first. `also`: said even when it is the same. */
export function withWas(before: Wrap, after: Wrap, author: string, time: string, also: string[] = []): Wrap {
  const old = formerElement(before), now = withoutWas(after), a = styleOf(old), b = styleOf(now);
  const was: Was = { author, time, css: new Map() };
  for (const p of new Set([...a.keys(), ...b.keys()])) if (a.get(p) !== b.get(p) || also.includes(p)) was.css.set(p, a.get(p) ?? UNSET);
  for (const k of ['class', 'lang', 'dir'] as const) if ((get(old, k) ?? '') !== (get(now, k) ?? '')) was[k] = get(old, k) ?? '';
  if (old.tag !== now.tag) was.tag = old.tag;
  return saysNothing(was) ? now : { ...now, attrs: [...now.attrs, ...wasAttrs(was)] };
}
