// What text looks like at a place in the file, and how to write it so that it looks as the
// document has it. Text goes back into the inline elements it was read from, and
// only what differs from the look they give it there is written beside them. So it stays tied
// to its style: a change of the style in the stylesheet reaches it.
import { parseDeclarations } from './css';
import { asWritten } from './theme';
import { carriedLetters, LETTER_CSS, LETTER_PROPS, linesCss, linesOf, oneKind, sameLetter, writeLines, type TextLine } from './letters';
import { wrapKey, type InlineStyle, type Wrap } from './model';
import { lineHeightPx, type Cascade, type Computed, type Element } from './style';

/**
 * What an element shows of the inline element around it without inheriting it: the text of
 * <sup><a>1</a></sup> is raised with the sup, and a background is seen behind what is inside
 * it (<mark><b>).
 */
export function carried(c: Computed, around: Computed): Computed {
  if (c.verticalAlign === 'baseline' && around.verticalAlign !== 'baseline') c = { ...c, verticalAlign: around.verticalAlign };
  if (c.backgroundColor === 'transparent' && around.backgroundColor !== 'transparent') c = { ...c, backgroundColor: around.backgroundColor };
  return carriedLetters(c, around);
}

/** The stylesheet and the elements of a file that was read. */
export class Look {
  private byNode = new Map<unknown, Element>();

  constructor(readonly cascade: Cascade, readonly root: Element) {
    cascade.quiet = true;
    const walk = (el: Element) => { this.byNode.set(el.src, el); for (const c of el.children) if (typeof c !== 'string') walk(c); };
    walk(root);
  }

  /** How many elements it knows. */
  get size(): number { return this.byNode.size; }
  element(node: unknown): Element | undefined { return this.byNode.get(node); }

  computed(el: Element): Computed {
    return this.cascade.compute(el, el.parent ? this.computed(el.parent as Element) : null);
  }
}

export type Props = keyof Omit<InlineStyle, 'key' | 'wrap'>;

const num = (n: number) => String(+n.toFixed(4));
const GENERIC = new Set(['serif', 'sans-serif', 'monospace', 'cursive', 'fantasy', 'system-ui', 'math', 'emoji', 'fangsong']);

/** One property of a style, as CSS. The language is an attribute, not here. */
const CSS: Record<Exclude<Props, 'lang'>, (s: InlineStyle) => string | string[]> = {
  ...LETTER_CSS,
  fontFamily: (s) => `font-family: ${s.fontFamily.map((f) => (GENERIC.has(f) ? f : `"${f.replace(/"/g, '\\"')}"`)).join(', ')}`,
  fontSize: (s) => `font-size: ${num(s.fontSize)}px`,
  fontWeight: (s) => `font-weight: ${s.fontWeight}`,
  fontStyle: (s) => `font-style: ${s.fontStyle}`,
  fontKerning: (s) => `font-kerning: ${s.fontKerning}`,
  letterSpacing: (s) => `letter-spacing: ${s.letterSpacing ? `${num(s.letterSpacing)}px` : 'normal'}`,
  verticalAlign: (s) => `vertical-align: ${s.verticalAlign}`,
  lineHeight: (s) => `line-height: ${num(s.lineHeight)}px`,
  textDecoration: (s) => linesCss(linesOf(s.textDecoration)),
  color: (s) => `color: ${s.color}`,
  backgroundColor: (s) => `background-color: ${s.backgroundColor}`,
};

/** What a style says of some of its properties, as CSS. */
export const saidOfStyle = (s: InlineStyle, k: Exclude<Props, 'lang'>): string[] => [CSS[k](s)].flat();
/** Every inline property of a style, as CSS: reading it gives the same style. */
export const inlineCss = (s: InlineStyle): string => (Object.keys(CSS) as (keyof typeof CSS)[]).filter((k) => (k !== 'fontKerning' || s.fontKerning) && !((LETTER_PROPS as readonly string[]).includes(k) && s[k] === undefined)).flatMap((k) => CSS[k](s)).join('; ');

/** The properties in which text in `c` does not look as `s`. */
function differs(c: Computed, s: InlineStyle): Props[] {
  const out: Props[] = [];
  if (c.fontFamily.join(',') !== s.fontFamily.join(',')) out.push('fontFamily');
  if (num(c.fontSize) !== num(s.fontSize)) out.push('fontSize');
  if (c.fontWeight !== s.fontWeight) out.push('fontWeight');
  if (c.fontStyle !== s.fontStyle) out.push('fontStyle');
  if (s.fontKerning && c.fontKerning !== s.fontKerning) out.push('fontKerning');
  if (num(c.letterSpacing) !== num(s.letterSpacing ?? 0)) out.push('letterSpacing');
  if (c.lang !== s.lang) out.push('lang');
  if (c.verticalAlign !== s.verticalAlign) out.push('verticalAlign');
  if (num(lineHeightPx(c)) !== num(s.lineHeight)) out.push('lineHeight');
  if (c.textDecoration !== s.textDecoration) out.push('textDecoration');
  if (c.color !== s.color) out.push('color');
  if (c.backgroundColor !== s.backgroundColor) out.push('backgroundColor');
  for (const k of LETTER_PROPS) if (!sameLetter(c, s, k)) out.push(k);
  return out;
}

const same = (a: TextLine, b: TextLine) => writeLines([a]) === writeLines([b]);
const hasLine = (d: string, l: TextLine) => linesOf(d).some((x) => same(x, l));
/** What nothing inside an element takes off it: a line, a raise, a background. */
function sticks(c: Computed, s: InlineStyle): Exclude<Props, 'lang'>[] {
  const out: Exclude<Props, 'lang'>[] = [];
  if (linesOf(c.textDecoration).some((l) => !hasLine(s.textDecoration, l))) out.push('textDecoration');
  if (c.verticalAlign !== 'baseline' && s.verticalAlign === 'baseline') out.push('verticalAlign');
  if (c.backgroundColor !== 'transparent' && s.backgroundColor === 'transparent') out.push('backgroundColor');
  if (c.rise && !sameLetter(c, s, 'rise')) out.push('rise');
  if (c.outline && !s.outline) out.push('outline');
  return out;
}

/** The attributes with these declarations in `style`, in place of what it said of the same properties. */
export function withStyle(attrs: Wrap['attrs'], css: string[]): Wrap['attrs'] {
  if (!css.length) return attrs;
  css = css.map(asWritten);
  const old = attrs.find((a) => a.name === 'style');
  const mine = new Set(css.map((d) => d.slice(0, d.indexOf(':'))));
  let was = old?.value.trim().replace(/;\s*$/, '') ?? '';
  const decls = parseDeclarations(was);
  if (decls.some((d) => mine.has(d.property))) was = decls.filter((d) => !mine.has(d.property)).map((d) => `${d.property}: ${d.value}${d.important ? ' !important' : ''}`).join('; ');
  const value = [was, ...css].filter(Boolean).join('; ');
  return old ? attrs.map((a) => (a === old ? { ...a, value } : a)) : [...attrs, { name: 'style', value }];
}

const withAttr = (attrs: Wrap['attrs'], name: string, value: string): Wrap['attrs'] => [...attrs.filter((a) => a.name !== name), { name, value }];

/** What a reading says of its look, where the element around it says another than the letter under it. */
export const readingCss = (s: InlineStyle, c: Computed): string => [
  ...(Math.abs(s.fontSize - c.fontSize) > 1e-3 ? [`font-size: ${num(s.fontSize / 2)}px`] : []),
  ...(['fontFamily', 'fontWeight', 'fontStyle', 'color'] as const).filter((k) => String(s[k]) !== String(c[k])).map((k) => CSS[k](s)),
].join('; ');

/** An element text is being written in. */
export interface Frame {
  wrap: Wrap;
  key: string;
  el: Element;
  c: Computed;
  /** The last element written in it. */
  last: Element | null;
}

const PLAIN = new Set(['b', 'strong', 'i', 'em', 'u', 's', 'sup', 'sub', 'mark', 'span']);

export class Dresser {
  constructor(private readonly look: Look) {}

  /** An element as the stylesheet sees it at a place. */
  element(w: Wrap, parent: Element | null, prev: Element | null): Element {
    return { tag: w.tag, attrs: Object.fromEntries(w.attrs.map((a) => [a.name.toLowerCase(), a.value])), parent, prev, children: [] };
  }

  /** What stands in an element, as its text sees it: a block's own background is drawn by its box. */
  block(w: Wrap, parent: Element | null, prev: Element | null, box = true): Frame {
    const el = this.element(w, parent, prev);
    const c = this.look.cascade.compute(el, parent ? this.look.computed(parent) : null);
    return { wrap: w, key: '', el, c: box ? { ...c, backgroundColor: 'transparent', rise: 0, outline: undefined } : c, last: null };
  }

  /** Text directly in an element of the file, beside blocks (an anonymous block). */
  inside(el: Element): Frame {
    return { wrap: { tag: el.tag, attrs: [] }, key: '', el, c: { ...this.look.computed(el), backgroundColor: 'transparent', rise: 0, outline: undefined }, last: null };
  }

  /** These elements as they are, those of them that are open first. */
  plain(block: Frame, open: Frame[], wraps: Wrap[]): Frame[] {
    const out = [block];
    for (const w of wraps) {
      const at = out.length, has = open[at];
      out.push(out[at - 1] === open[at - 1] && has && !has.wrap.ref && has.key === wrapKey([w]) ? has : this.enter(out[at - 1], w));
    }
    return out.slice(1);
  }

  /** A block's element that gives its text the block's own look and direction: with what its place does not give it. */
  dressBlock(w: Wrap, base: InlineStyle | undefined, dir: 'ltr' | 'rtl', styles: InlineStyle[], parent: Element | null, prev: Element | null, box = true): Frame {
    let f = this.block(w, parent, prev, box);
    const again = (attrs: Wrap['attrs']) => { w = { ...w, attrs }; f = this.block(w, parent, prev, box); };
    if (f.c.direction !== dir) again(withAttr(w.attrs, 'dir', dir));
    if (f.c.direction !== dir) again(withStyle(w.attrs, [`direction: ${dir}`]));
    if (!base) return f;
    // A line under the whole block that some of its text does not have: nothing inside takes it off.
    const all = linesOf(base.textDecoration).filter((l) => styles.every((s) => hasLine(s.textDecoration, l))), lines = oneKind(writeLines(all)) ? all : all.slice(0, 1);
    const own = { ...base, textDecoration: writeLines(lines), rise: f.c.rise, outline: f.c.outline, verticalAlign: f.c.verticalAlign, backgroundColor: f.c.backgroundColor };
    if (f.c.lang !== own.lang) again(own.lang ? withAttr(w.attrs, 'lang', own.lang) : w.attrs);
    this.settle(() => f.c, own, (css) => again(withStyle(w.attrs, css)));
    return f;
  }

  /** Write what differs, until nothing does. The line height last: it follows the size. */
  private settle(c: () => Computed, s: InlineStyle, write: (css: string[]) => void) {
    for (const mark of ['', '', ' !important']) {
      const d = differs(c(), s).filter((k) => k !== 'lang') as Exclude<Props, 'lang'>[];
      if (!d.length) return;
      const now = d.length > 1 && d.includes('fontSize') ? d.filter((k) => k !== 'lineHeight') : d;
      write(now.flatMap((k) => CSS[k](s)).map((x) => x + mark));
    }
  }

  private enter(at: Frame, wrap: Wrap): Frame {
    const el = this.element(wrap, at.el, at.last);
    return { wrap, key: wrapKey([wrap]), el, c: carried(this.look.cascade.compute(el, at.c), at.c), last: null };
  }

  /**
   * The elements for text of a style in the block `open[0]`, of which `open` are open now.
   * The first ones may be those same frames: they stay open. `call`: a page reference or a note
   * call, whose element holds the style itself. `mine`: whether an element of the style's
   * still belongs to this text (a link of a note call does not go on to text typed after it).
   */
  frames(open: Frame[], s: InlineStyle, mine: (w: Wrap) => boolean, call?: Wrap): Frame[] {
    const out = [open[0]];
    let same = true;
    const add = (w: Wrap) => {
      const at = out.length, top = out[at - 1];
      const has = same ? open[at] : undefined;
      if (has && !has.wrap.ref && has.key === wrapKey([w])) { out.push(has); return has; }
      same = false;
      const f = this.enter(top, w);
      out.push(f);
      return f;
    };
    const drop = (was: Frame[]) => { out.length = 0; out.push(...was); same = out.every((f, i) => f === open[i]); };
    const put = (w: Wrap): Frame => {
      const before = out.slice();
      const f = add(w);
      const plain = PLAIN.has(w.tag) && !w.attrs.length;
      if (plain && differs(f.c, s).length > differs(before[before.length - 1].c, s).length) { drop(before); return before[before.length - 1]; }
      const over = sticks(f.c, s).filter((k) => !sticks(before[before.length - 1].c, s).includes(k));
      if (!over.length) return f;
      drop(before);
      return plain ? before[before.length - 1] : add({ ...w, attrs: withStyle(w.attrs, over.flatMap((k) => CSS[k](s))) });
    };
    let called = false;
    for (const w of s.wrap ?? []) if (mine(w)) { put(w); if (call && (call.tag === 'a' ? w.tag === 'a' : w.ref)) called = true; }
    if (call && !called) put(call);
    const top = () => out[out.length - 1];
    if (call && top().wrap.ref) {
      // A page reference is read by its own element alone.
      const base = out.slice(0, -1);
      let w = top().wrap;
      const again = (attrs: Wrap['attrs']) => { w = { ...w, attrs }; drop(base); add(w); };
      if (top().c.lang !== s.lang) again(withAttr(w.attrs, 'lang', s.lang));
      this.settle(() => top().c, s, (css) => again(withStyle(w.attrs, css)));
      return out;
    }
    // Lines of two kinds: an element for each.
    if (!oneKind(s.textDecoration)) for (const l of linesOf(s.textDecoration)) if (!hasLine(top().c.textDecoration, l)) add({ tag: l.line === 'underline' ? 'u' : 's', attrs: writeLines([l]) === l.line ? [] : withStyle([], linesCss([l])) });
    // Raised letters moved further: one property says both, so an element for each.
    if (s.rise && s.verticalAlign !== 'baseline' && top().c.verticalAlign === 'baseline' && !sameLetter(top().c, s, 'rise')) add({ tag: 'span', attrs: withStyle([], LETTER_CSS.rise({ rise: s.rise - top().c.rise })) });
    // What is left: as an element of HTML where one says just that, and the rest in a span.
    for (let left = differs(top().c, s); left.length;) {
      const more = linesOf(s.textDecoration).filter((l) => !hasLine(top().c.textDecoration, l)).map((l) => l.line);
      const tags = [left.includes('fontWeight') && s.fontWeight > top().c.fontWeight && 'b', left.includes('fontStyle') && s.fontStyle === 'italic' && 'i', more.includes('underline') && 'u', more.includes('line-through') && 's',
        left.includes('verticalAlign') && s.verticalAlign !== 'baseline' && (s.verticalAlign === 'super' ? 'sup' : 'sub')].filter((t) => typeof t === 'string');
      const before = out.slice();
      let found = false;
      for (const tag of tags) {
        const now = differs(add({ tag, attrs: [] }).c, s);
        if (now.length < left.length && now.every((k) => left.includes(k))) { left = now; found = true; break; }
        drop(before);
      }
      if (found) continue;
      let w: Wrap = { tag: 'span', attrs: left.includes('lang') ? [{ name: 'lang', value: s.lang }] : [] };
      const c0 = top().c;
      let c = this.enter(top(), w).c;
      this.settle(() => c, s, (css) => { w = { ...w, attrs: withStyle(w.attrs, css) }; c = this.enter({ ...before[before.length - 1], c: c0 }, w).c; });
      add(w);
      break;
    }
    return out;
  }
}

