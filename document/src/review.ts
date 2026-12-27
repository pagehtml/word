// What a reviewer leaves in a text: text put in and text taken out, as the
// elements `ins` and `del` around it, and comments, whose text is out of the page and which
// the text they speak of points at. All of it stands on the runs, as a link does, so it is
// split, joined, copied and undone with the text.
import { REVIEW } from './roles';
import { linesOfText, saidHtml, type SaidLine } from './said';
import { POINT, TEMPLATE_NAME, type Block, type CellPos, type TablePos, type Doc, type InlineStyle, type Wrap, styleKey, withWrap, wrapKey } from './model';
import { elementOf, mainTree } from './serialize';
import { Dresser, saidOfStyle, type Frame, type Look, type Props } from './dress';
import { LETTER_PROPS, letterLook, sameLetter } from './letters';
import { frameOf, restyled } from './reform';
import { lookAs, paragraphStyles, styleOf } from './format';
import type { DocStyle } from './styles';
import { lineHeightPx, type Computed } from './style';
import { tableChanges } from './table';
import { cellIn } from './tableparts';
import { formerElement, isWasAttr, saysNothing, UNSET, wasAttrs, wasOf, type Was } from './was';

export interface Comment { id: string; author: string; /** ISO 8601, as the file has it; may be empty. */ time: string; text: string; /** Its lines, when there is more in them than text. */ lines?: SaidLine[]; replies: Reply[]; /** Settled. */ done?: true }
export interface Reply { author: string; time: string; text: string; lines?: SaidLine[] }
export type ChangeKind = 'ins' | 'del';
/** What one author changed: text put in or taken out, one stretch, also through the ends of paragraphs; or how something looks. */
export interface TrackedChange {
  kind: ChangeKind | 'look'; author: string; time: string;
  /** What it is of; missing: text. */
  of?: 'block' | 'rows' | 'cells' | 'table';
  /** The properties and attributes whose values are others now. */
  says?: string[];
  places: { block: number; start: number; end: number }[];
  /** The end of its last paragraph is in it too: that paragraph and this one are one without it. */
  joins?: number;
  /** Its last paragraph has none after it in its text (a table follows, or the text ends), and its end is in the change too: all of that paragraph goes with it. */
  whole?: number;
  /** The other half of a move has the same (`data-pagehtml-move`). */
  move?: string;
  /** Of rows, cells or a table: which table, and which rows, or the first row and column of which cells. */
  table?: number;
  rows?: number[];
  cells?: [number, number][];
}
/** A paragraph's classes are its style and what it adds to it: what they come to is what changed. */
function saidOfBlock(doc: Doc, b: Block, was: Was, styles: DocStyle[]): string[] {
  const el = elementOf(b)!, former = formerElement(el);
  if (was.class === undefined) return saidIn(was);
  const a = lookAs(doc, b, former), z = lookAs(doc, b, el), of = (w: Wrap) => styleOf({ ...b, type: w.tag, element: w }, styles);
  const other = a && z ? (Object.keys({ ...a, ...z }) as (keyof typeof a)[]).filter((k) => !/^(raw|textAlignOwn|page)$/.test(k) && JSON.stringify(a[k]) !== JSON.stringify(z[k])).map((k) => k.replace(/[A-Z]/g, (c) => `-${c.toLowerCase()}`)) : [];
  return [...(of(former) !== of(el) ? ['class'] : []), ...saidIn(was).filter((k) => k !== 'class'), ...other];
}
const saidIn = (w: Was) => [...w.css.keys(), ...(['class', 'tag', 'lang', 'dir'] as const).filter((k) => w[k] !== undefined)];

const valueOf = (w: Wrap | undefined, name: string) => w?.attrs.find((a) => a.name === name)?.value;
export const isComment = (w: Wrap) => w.tag === 'span' && w.attrs.some((a) => a.name === 'aria-details');
/** An element that says something of the text, and nothing of its look. */
export const isReview = (w: Wrap) => w.tag === 'ins' || w.tag === 'del' || isComment(w) || isLookChange(w);

export const changeOf = (s: InlineStyle | undefined, kind: ChangeKind): Wrap | undefined => s?.wrap?.find((w) => w.tag === kind);
export const authorOf = (w: Wrap): string => valueOf(w, 'data-pagehtml-author') ?? '';
export const commentsAt = (s: InlineStyle | undefined): string[] => (s?.wrap ?? []).filter(isComment).flatMap((w) => valueOf(w, 'aria-details')!.split(/\s+/)).filter(Boolean);

/** What stands around a text by itself to say how it looked before (was.ts). */
export const isLookChange = (w: Wrap) => w.tag === 'span' && w.attrs.some((a) => isWasAttr(a.name));
export const lookChangeOf = (s: InlineStyle | undefined): Wrap | undefined => s?.wrap?.find(isLookChange);

interface Said { ids: string[]; ins: Wrap | undefined; del: Wrap | undefined; look: Wrap | undefined }
const saidOf = (s: InlineStyle): Said => ({ ids: commentsAt(s), ins: changeOf(s, 'ins'), del: changeOf(s, 'del'), look: lookChangeOf(s) });
/** The style in these elements: comments outside, then what was put in, then what was taken out, then how it looked, and the rest as it was. */
function dressed(doc: Doc, s: InlineStyle, { ids, ins, del, look }: Said): InlineStyle {
  const wrap = [...(ids.length ? [{ tag: 'span', attrs: [{ name: 'aria-details', value: ids.join(' ') }] }] : []), ...(ins ? [ins] : []), ...(del ? [del] : []), ...(look ? [look] : []), ...(s.wrap ?? []).filter((w) => !isReview(w))];
  return wrapKey(wrap) === wrapKey(s.wrap) ? s : doc.style(withWrap({ ...s }, wrap));
}
/** `move`: the name both halves of a move have. */
export function withChange(doc: Doc, s: InlineStyle, kind: ChangeKind, author: string, time: string, move?: string): InlineStyle {
  const w: Wrap = { tag: kind, attrs: [...(author ? [{ name: 'data-pagehtml-author', value: author }] : []), ...(time ? [{ name: 'datetime', value: time }] : []), ...(move !== undefined ? [{ name: 'data-pagehtml-move', value: move }] : [])] };
  return dressed(doc, s, { ...saidOf(s), [kind]: w });
}
/** Text in a change, as one half of a move with this name. */
export function withMove(doc: Doc, s: InlineStyle, kind: ChangeKind, name: string): InlineStyle {
  const x = saidOf(s), w = x[kind];
  return w ? dressed(doc, s, { ...x, [kind]: { ...w, attrs: [...w.attrs.filter((a) => a.name !== 'data-pagehtml-move'), { name: 'data-pagehtml-move', value: name }] } }) : s;
}
export const withoutChange = (doc: Doc, s: InlineStyle, ...kinds: ChangeKind[]): InlineStyle => { const x = saidOf(s); return dressed(doc, s, { ...x, ...(kinds.includes('ins') ? { ins: undefined } : {}), ...(kinds.includes('del') ? { del: undefined } : {}) }); };
export const withComment = (doc: Doc, s: InlineStyle, id: string): InlineStyle => dressed(doc, s, { ...saidOf(s), ids: [...new Set([...commentsAt(s), id])] });
export const withoutComment = (doc: Doc, s: InlineStyle, id: string): InlineStyle => dressed(doc, s, { ...saidOf(s), ids: commentsAt(s).filter((x) => x !== id) });
/** A style made anew for text keeps what reviewers said of it. */
export const keepReview = (doc: Doc, made: InlineStyle, of: InlineStyle): InlineStyle => (of.wrap?.some(isReview) ? dressed(doc, made, saidOf(of)) : made);

// The look of text.

/** The properties of a style each property of CSS says something of. */
const SAYS: Record<string, Exclude<Props, 'lang' | 'lineHeight'>[]> = {
  'font-family': ['fontFamily'], 'font-size': ['fontSize'], 'font-weight': ['fontWeight'], 'font-style': ['fontStyle'], 'font-kerning': ['fontKerning'], 'letter-spacing': ['letterSpacing'], 'vertical-align': ['verticalAlign', 'rise'],
  'text-decoration': ['textDecoration'], 'text-decoration-line': ['textDecoration'], 'text-decoration-style': ['textDecoration'], 'text-decoration-color': ['textDecoration'], 'text-decoration-thickness': ['textDecoration'], 'text-decoration-skip-spaces': ['textDecoration'],
  color: ['color'], 'background-color': ['backgroundColor'], 'text-transform': ['caps'], 'font-variant-caps': ['caps'], '--pagehtml-letter-width': ['stretch'], outline: ['outline'], 'text-shadow': ['shadow'], '-webkit-text-stroke': ['stroke'],
  'font-variant-ligatures': ['joins'], 'font-variant-numeric': ['figures'], 'font-feature-settings': ['sets'], 'text-emphasis-style': ['marks'], 'text-emphasis-position': ['marksUnder'],
};
const classIn = (s: InlineStyle) => s.wrap?.filter((w) => !isReview(w) && w.tag === 'span').map((w) => valueOf(w, 'class')).filter((c) => c !== undefined).join(' ') ?? '';
const plainLook = (doc: Doc, s: InlineStyle) => (lookChangeOf(s) ? dressed(doc, s, { ...saidOf(s), look: undefined }) : s);

/** What a text's paragraph and its style of characters give it. An element that gives it a look of its own (`u`) gives the one it has now. */
function aroundText(look: Look, frame: Frame, s: InlineStyle): { dresser: Dresser; around: Frame } {
  const dresser = new Dresser(look);
  return { dresser, around: dresser.plain(frame, [frame], (s.wrap ?? []).filter((w) => !isReview(w) && !w.ref && (w.tag === 'a' || valueOf(w, 'class') !== undefined))).pop() ?? frame };
}

/** Text as it looked before the change it is in: the change is rejected. */
export function formerStyle(doc: Doc, b: Block, s: InlineStyle): InlineStyle {
  const was = wasOf(lookChangeOf(s)), look = mainTree(doc)?.look, frame = was && frameOf(doc, b);
  if (!was) return s;
  let out = plainLook(doc, s);
  if (was.class !== undefined) {
    const bare = (out.wrap ?? []).flatMap((w) => (isReview(w) || w.tag !== 'span' ? [w] : w.attrs.length > 1 || valueOf(w, 'class') === undefined ? [{ ...w, attrs: w.attrs.filter((a) => a.name !== 'class') }] : []));
    out = doc.style(withWrap({ ...out }, [...bare, ...(was.class ? [{ tag: 'span', attrs: [{ name: 'class', value: was.class }] }] : [])]));
  }
  if (look && frame && was.css.size) {
    const { dresser, around } = aroundText(look, frame, out);
    const text = [...was.css].filter(([, v]) => v !== UNSET).map(([p, v]) => `${p}: ${v}`).join('; ');
    const said = look.cascade.compute(dresser.element({ tag: 'span', attrs: [{ name: 'style', value: text }] }, around.el, around.last), around.c);
    const change: Record<string, unknown> = {};
    for (const [p, v] of was.css) for (const k of SAYS[p] ?? []) change[k] = (v === UNSET ? around.c : said)[k as keyof typeof said];
    if (!out.fontKerning && change.fontKerning === undefined) delete change.fontKerning;
    out = restyled(doc, b, out, change as Partial<InlineStyle>);
    if (was.css.has('line-height') && was.css.get('line-height') !== UNSET) out = doc.restyle(out, { lineHeight: lineHeightPx(said) });
  }
  return was.lang === undefined ? out : doc.restyle(out, { lang: was.lang });
}
export const withoutLookChange = plainLook;

/** A text as it would look in the paragraph as it was: what the paragraph's change did to it is the paragraph's to give back. */
function inFormer(doc: Doc, b: Block, s: InlineStyle): { s: InlineStyle; frame: Frame | undefined } {
  const look = mainTree(doc)?.look, frame = frameOf(doc, b), el = elementOf(b), was = el && wasOf(el) && formerElement(el);
  if (!look || !frame || !was) return { s, frame };
  const dresser = new Dresser(look), wraps = (s.wrap ?? []).filter((w) => !isReview(w) && !w.ref), at = (f: Frame) => styleAs(dresser.plain(f, [f], wraps).pop()?.c ?? f.c, s);
  const former = frameOf(doc, b, was)!, now = at(frame), then = at(former), out: InlineStyle = { ...s };
  // What an edit gave it since it was read stands as it is.
  const take = <K extends keyof InlineStyle>(k: K) => { if (String(now[k] ?? '') !== String(s[k] ?? '')) return; if (then[k] === undefined) delete out[k]; else out[k] = then[k]; };
  for (const k of new Set([...Object.keys(now), ...Object.keys(then)]) as Set<keyof InlineStyle>) if (k !== 'key' && k !== 'wrap') take(k);
  out.key = styleKey(out);
  return { s: withWrap(out, s.wrap), frame: former };
}
/** Text as it would look if only its paragraph's change were refused. */
export const inParagraphBefore = (doc: Doc, b: Block, s: InlineStyle): InlineStyle => inFormer(doc, b, s).s;
/** The style an element's text has. */
function styleAs(c: Computed, like: InlineStyle): InlineStyle {
  const made: InlineStyle = { key: '', fontFamily: c.fontFamily, fontSize: c.fontSize, fontWeight: c.fontWeight, fontStyle: c.fontStyle, ...(like.fontKerning ? { fontKerning: c.fontKerning } : {}), lang: c.lang, verticalAlign: c.verticalAlign, lineHeight: lineHeightPx(c), textDecoration: c.textDecoration, color: c.color, backgroundColor: c.backgroundColor, ...(c.letterSpacing ? { letterSpacing: c.letterSpacing } : {}), ...letterLook(c) };
  made.key = styleKey(made);
  return made;
}

/** `now`, the look a text takes in place of `before`, with what changed between them said around it. Several changes are one, against what was first. `also`: said as values, whatever the paragraph gives. */
export function withLookChange(doc: Doc, b: Block, before: InlineStyle, now: InlineStyle, author: string, time: string, also: Exclude<Props, 'lang'>[] = []): InlineStyle {
  const first = formerStyle(doc, b, before), { s: old, frame } = inFormer(doc, b, first), turned = !!wasOf(elementOf(b)), made = plainLook(doc, now), css = new Map<string, string>();
  // What its paragraph gave it is not said as a value: it follows the paragraph, also when that is another again.
  const look = mainTree(doc)?.look, given = look && frame ? aroundText(look, frame, old).around.c : undefined;
  const put = (k: Exclude<Props, 'lang'>) => {
    // What was said already stays as it is.
    const has = names(k);
    for (const p of has) css.set(p, said0!.css.get(p)!);
    if (has.length) return;
    const from = given && (k === 'lineHeight' ? false : (LETTER_PROPS as readonly string[]).includes(k) ? sameLetter(given, old, k as (typeof LETTER_PROPS)[number]) : String(given[k as keyof typeof given] || '') === String(old[k] || ''));
    for (const d of saidOfStyle(old, k)) css.set(d.slice(0, d.indexOf(':')), from ? UNSET : d.slice(d.indexOf(':') + 1).trim());
  };
  const said0 = wasOf(lookChangeOf(before)), names = (k: string) => Object.keys(SAYS).filter((p) => (SAYS[p] as string[]).includes(k) && said0?.css.has(p));
  // In a paragraph that was changed too, what was said once stays: the same look may stand on another thing there.
  const differ = (k: keyof InlineStyle) => String(first[k] ?? '') !== String(made[k] ?? '') || (turned && names(k).length > 0);
  for (const k of ['fontFamily', 'fontSize', 'fontWeight', 'fontStyle', 'letterSpacing', 'textDecoration', 'color', 'backgroundColor', 'caps', 'stretch', 'outline', 'shadow', 'stroke', 'joins', 'figures', 'sets', 'marks', 'marksUnder'] as const) if (differ(k)) put(k);
  if (differ('fontKerning') && old.fontKerning) put('fontKerning');
  if (differ('verticalAlign') || differ('rise')) put(old.rise && old.verticalAlign === 'baseline' ? 'rise' : 'verticalAlign');
  for (const k of also) for (const d of saidOfStyle(before, k)) css.set(d.slice(0, d.indexOf(':')), d.slice(d.indexOf(':') + 1).trim());
  const was: Was = { author, time, css, ...(classIn(old) !== classIn(made) ? { class: classIn(old) } : {}), ...(old.lang !== made.lang ? { lang: old.lang } : {}) };
  const said = () => dressed(doc, made, { ...saidOf(made), look: saysNothing(was) ? undefined : { tag: 'span', attrs: wasAttrs(was) } });
  let out = said();
  if (frame && !turned && Math.abs(formerStyle(doc, b, out).lineHeight - old.lineHeight) > 0.001) { put('lineHeight'); out = said(); }
  return out;
}

/** The paragraph after this one in the same text; none at the end of a cell, a caption, a note or the document. */
function after(doc: Doc, i: number): number {
  const { blocks } = doc, b = blocks[i];
  let k = i + 1;
  while (b.note === undefined && blocks[k]?.note !== undefined) k++;
  return blocks[k] && blocks[k].note === b.note && blocks[k].endnote === b.endnote && blocks[k].cell === b.cell && blocks[k].caption === b.caption ? k : -1;
}
/** The paragraphs of cells, one place for each; those with none have the table's first. `i`: a block of it. */
function placesIn(doc: Doc, i: number, t: TablePos, cells: CellPos[]): TrackedChange['places'] {
  const has = new Set(cells), out: TrackedChange['places'] = [], { blocks } = doc;
  for (let k = i; k < blocks.length; k++) {
    if (blocks[k].note !== undefined) continue;
    const c = cellIn(blocks[k], t);
    if (!c) break;
    if (has.has(c)) out.push({ block: blocks[k].id, start: 0, end: blocks[k].text.length });
  }
  return out.length ? out : [{ block: blocks[i].id, start: 0, end: 0 }];
}
/** Every change that waits for an answer, in the order of the text. */
export function changesOf(doc: Doc): TrackedChange[] {
  const out: TrackedChange[] = [], { blocks } = doc;
  // Changes that go on into the paragraph with this number, over its end.
  const open = new Map<number, TrackedChange[]>();
  let styles: DocStyle[] | undefined;
  const seen = new Set<TablePos>();
  blocks.forEach((b, i) => {
    const from = open.get(i) ?? [], on: Partial<Record<ChangeKind, TrackedChange>> = {};
    open.delete(i);
    const around: TablePos[] = [];
    for (let c = b.note === undefined ? b.cell : undefined; c; c = c.table.parent) if (!seen.has(c.table)) { seen.add(c.table); if (c.table.reviewed) around.unshift(c.table); }
    for (const t of around) for (const { cells, rows, ...c } of tableChanges(t)) out.push({ ...c, table: t.id, places: placesIn(doc, i, t, cells), ...(c.of === 'rows' ? { rows } : c.of === 'cells' ? { cells: cells.map((x) => [x.row, x.col] as [number, number]) } : {}) });
    const was = wasOf(elementOf(b));
    if (was) out.push({ kind: 'look', of: 'block', author: was.author, time: was.time, says: saidOfBlock(doc, b, was, styles ??= paragraphStyles(doc)), places: [{ block: b.id, start: 0, end: b.text.length }] });
    const past = (c: TrackedChange, k: number) => { c.joins = blocks[k].id; (open.get(k) ?? open.set(k, []).get(k)!).push(c); };
    let look: TrackedChange | undefined;
    for (const r of b.runs ?? []) {
      if (r.end <= r.start) continue;
      for (const kind of ['ins', 'del'] as const) {
        const w = changeOf(r.style, kind), at = on[kind];
        if (!w) { delete on[kind]; continue; }
        const author = authorOf(w), move = valueOf(w, 'data-pagehtml-move'), same = (c: TrackedChange) => c.author === author && c.move === move, before = r.start ? undefined : from.find((c) => c.kind === kind && same(c));
        if (at && same(at)) at.places[at.places.length - 1].end = r.end;
        else if (before) { on[kind] = before; delete before.joins; before.places.push({ block: b.id, start: 0, end: r.end }); }
        else out.push(on[kind] = { kind, author, time: valueOf(w, 'datetime') ?? '', places: [{ block: b.id, start: r.start, end: r.end }], ...(move !== undefined ? { move } : {}) });
      }
      const w = wasOf(lookChangeOf(r.style));
      if (!w) { look = undefined; continue; }
      if (look?.author === w.author) { look.places[0].end = r.end; look.says = [...new Set([...look.says!, ...saidIn(w)])]; } else out.push(look = { kind: 'look', author: w.author, time: w.time, says: saidIn(w), places: [{ block: b.id, start: r.start, end: r.end }] });
    }
    // The end of the paragraph alone, or with a change that comes up to it.
    if (!b.end) return;
    const k = after(doc, i);
    const { kind, author, time } = b.end, at = on[kind], go = at?.author === author && at.places.at(-1)!.end === b.text.length ? at : b.text ? undefined : from.find((c) => c.kind === kind && c.author === author), n = b.text.length;
    if (k >= 0 && go?.joins === blocks[k].id) return;
    // Before a new table: the end came with it, and is a change of its own when the table is gone.
    if (k < 0 && (b.text ? !go || go.places.at(-1)!.start > 0 : !go && b.end.kind === 'ins' && blocks[i + 1]?.cell?.change === 'ins')) return;
    if (go && !b.text) go.places.push({ block: b.id, start: 0, end: 0 });
    const c = go ?? { kind, author, time, places: [{ block: b.id, start: n, end: n }] };
    if (!go) out.push(c);
    if (k < 0) c.whole = b.id; else past(c, k);
  });
  return out;
}

/** The comments of the document by id, those no text points at too: text that comes back finds its own. */
export function commentsOf(doc: Doc): Map<string, Comment> { const t = mainTree(doc); return t ? (t.comments ??= new Map()) : new Map(); }
/** Where the text a comment speaks of is, in the order of the text. */
export function commentPlaces(doc: Doc): Map<string, TrackedChange['places']> {
  const out = new Map<string, TrackedChange['places']>();
  const of = (id: string) => out.get(id) ?? out.set(id, []).get(id)!;
  for (const b of doc.blocks) {
    // One of a place, and of no text.
    const points = (b.anchors ?? []).filter((a) => a.id.startsWith(POINT));
    const upTo = (end: number) => { while (points.length && points[0].offset <= end) { const a = points.shift()!; of(a.id.slice(POINT.length)).push({ block: b.id, start: a.offset, end: a.offset }); } };
    for (const r of b.runs ?? []) if (r.end > r.start) {
      upTo(r.start);
      for (const id of commentsAt(r.style)) {
        const at = of(id), tail = at[at.length - 1];
        if (tail?.block === b.id && tail.end === r.start) tail.end = r.end; else at.push({ block: b.id, start: r.start, end: r.end });
      }
    }
    upTo(Infinity);
  }
  return out;
}
/** Whether the file asks for changes to be recorded. */
export const trackOf = (doc: Doc): boolean => !!mainTree(doc)?.track;
/** The template the document is of, by its name, or none. */
export const templateOf = (doc: Doc): string | undefined => mainTree(doc)?.template;
export function setTemplate(doc: Doc, name: string | undefined) { const t = mainTree(doc); if (t) t.template = name && TEMPLATE_NAME.test(name) ? name : undefined; }
export function setTrack(doc: Doc, on: boolean) { const t = mainTree(doc); if (t) t.track = on; }

/** A comment on a place of the text, between two letters or in an empty paragraph. */
export function putPoint(doc: Doc, block: number, offset: number, id: string) {
  const b = doc.get(block), list = [...(b.anchors ?? [])], k = list.findIndex((a) => a.offset > offset);
  list.splice(k < 0 ? list.length : k, 0, { id: POINT + id, offset });
  b.anchors = list; b.version++;
}
/** Takes the place of a comment away. Returns the paragraph it was in. */
export function dropPoint(doc: Doc, id: string): number | undefined {
  const b = doc.blocks.find((x) => x.anchors?.some((a) => a.id === POINT + id));
  if (!b) return undefined;
  b.anchors = b.anchors!.filter((a) => a.id !== POINT + id); b.version++;
  if (!b.anchors.length) delete b.anchors;
  return b.id;
}
export function freeComment(doc: Doc): string {
  const has = commentsOf(doc), ids = new Set(doc.blocks.flatMap((b) => (b.anchors ?? []).map((a) => a.id)));
  let n = has.size + 1;
  while (has.has(`comment-${n}`) || ids.has(`comment-${n}`)) n++;
  return `comment-${n}`;
}

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/\u00a0/g, '&nbsp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
/** The comments as a file holds them: in one hidden element, for no page shows them. */
export function commentsHtml(all: readonly Comment[]): string {
  if (!all.length) return '';
  const one = (x: Reply, more: string, inside: string) => `<div role="comment"${more}${x.author ? ` data-pagehtml-author="${esc(x.author)}"` : ''}${x.time ? ` data-pagehtml-time="${esc(x.time)}"` : ''}>${saidHtml(x.lines ?? linesOfText(x.text))}${inside}</div>`;
  return `<section hidden="" ${REVIEW}="">\n${all.map((c) => one(c, ` id="${esc(c.id)}"${c.done ? ' data-pagehtml-comment-done="true"' : ''}`, c.replies.map((r) => one(r, '', '')).join(''))).join('\n')}\n</section>`;
}
