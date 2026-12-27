// Word's equations (Office Math, ECMA-376 part 1, §22.1) as MathML, and back. Before the
// document is read each becomes a sign in the text; when it is HTML the sign becomes the equation.
import { mathHtml, plainLetter, styledText, type MathEl, type Variant } from '../../document/src/math';
import { say } from '../../document/src/words';
import { kid, treeOf, type X } from './shapes';
import type { Zip } from './zip';

const OPEN = '\ue040', CLOSE = '\ue041';
const el = (tag: string, kids: MathEl[], attrs?: Record<string, string>): MathEl => ({ tag, kids, ...(attrs && Object.keys(attrs).length ? { attrs } : {}) });
const token = (tag: string, text: string, attrs?: Record<string, string>): MathEl => ({ tag, text, kids: [], ...(attrs && Object.keys(attrs).length ? { attrs } : {}) });
const row = (k: MathEl[]): MathEl => (k.length === 1 ? k[0] : el('mrow', k));
const unesc = (t: string) => t.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&#(x?)([0-9a-f]+);/gi, (_a, x: string, n: string) => String.fromCodePoint(parseInt(n, x ? 16 : 10))).replace(/&amp;/g, '&');
const esc = (t: string) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

/** Accents: as Word has them, over a letter, and as they stand alone. */
const ACCENTS: [string, string][] = [['\u0302', '^'], ['\u0303', '~'], ['\u0305', '¯'], ['\u0304', '¯'], ['\u0307', '˙'], ['\u0308', '¨'], ['\u030c', 'ˇ'], ['\u0306', '˘'], ['\u0301', '´'], ['\u0300', '`'], ['\u20d7', '→'], ['\u0332', '_']];
const INTS = /^[∫∬∭∮∯∰]$/, BIG = /^[∑∏∐⋃⋂⋁⋀⨁⨂⨀∫∬∭∮∯∰]$/;
const LETTER = /[\p{L}\p{M}]/u, SIGN = /[\p{Sm}\p{P}\p{Sk}\u2190-\u21ff\u2200-\u22ff\u2061-\u2064]/u;
const KIND: Record<string, Record<string, Variant>> = {
  roman: { p: 'normal', b: 'bold', i: 'italic', bi: 'bold-italic' }, script: { p: 'script', i: 'script', b: 'bold-script', bi: 'bold-script' }, fraktur: { p: 'fraktur', i: 'fraktur', b: 'bold-fraktur', bi: 'bold-fraktur' }, 'double-struck': { p: 'double-struck', i: 'double-struck', b: 'double-struck', bi: 'double-struck' },
  'sans-serif': { p: 'sans-serif', i: 'sans-serif-italic', b: 'bold-sans-serif', bi: 'sans-serif-bold-italic' }, monospace: { p: 'monospace', i: 'monospace', b: 'monospace', bi: 'monospace' },
};

/** One `m:oMath` as MathML. `xml`: the text its tree was read from. */
export function mathOf(x: X, xml: string, display: boolean, lose: (what: string) => void = () => {}): MathEl {
  const val = (p: X | undefined, name: string) => { const k = kid(p, `m:${name}`); return k && (k.a['m:val'] === undefined ? '' : unesc(k.a['m:val'])); };
  const on = (p: X | undefined, name: string) => { const v = val(p, name); return v !== undefined && !/^(0|off|false)$/.test(v); };
  const inside = (p: X | undefined): MathEl[] => (p ? p.kids.flatMap(one) : []), arg = (p: X, name: string) => row(inside(kid(p, `m:${name}`)));
  function letters(t: string, kind: Variant, plain: boolean): MathEl[] {
    const out: MathEl[] = [], style = (c: string) => (plain ? c : styledText(c, kind));
    for (const m of t.matchAll(/\d+(?:[.,]\d+)*|[\u0590-\u08ff][\u0590-\u08ff\s"'״׳-]*|\s+|[\s\S]/gu)) {
      const c = m[0];
      if (/^\d/.test(c)) out.push(token('mn', kind === 'normal' || kind === 'italic' ? c : style(c)));
      else if (/^[\u0590-\u08ff]/.test(c)) out.push(token('mtext', c.trim()));
      else if (/^\s/.test(c)) { if (/[\u2002-\u200a\u205f\u00a0]/.test(c) || !plain) out.push(el('mspace', [], { width: { '\u2003': '1em', '\u2002': '0.5em', '\u2009': '0.1667em', '\u200a': '0.08em', '\u205f': '0.2222em', '\u2005': '0.25em', '\u2004': '0.3333em' }[c] ?? '0.25em' })); }
      else if (LETTER.test(c)) {
        const last = out[out.length - 1];
        // Upright letters one after the other are a word: a name, a unit.
        if (plain && last?.tag === 'mi' && LETTER.test(last.text!)) { last.text += c; delete last.attrs; }
        else out.push(kind === 'italic' ? token('mi', c) : plain ? token('mi', c, { mathvariant: 'normal' }) : token('mi', style(c)));
      } else out.push(token(SIGN.test(c) || /[<>=+|~^]/.test(c) ? 'mo' : 'mi', c === '-' ? '−' : c));
    }
    return out;
  }
  function one(p: X): MathEl[] {
    const pr = kid(p, `${p.name}Pr`);
    switch (p.name) {
      case 'm:r': {
        const t = p.kids.filter((k) => k.name === 'm:t' || k.name === 'w:t').map((k) => unesc(xml.slice(k.in, k.out))).join(''), rPr = kid(p, 'm:rPr');
        if (!t) return [];
        if (on(rPr, 'nor')) return [token('mtext', t.replace(/^ | $/g, '\u00a0'))];
        const kind = (KIND[val(rPr, 'scr') ?? 'roman'] ?? KIND.roman)[val(rPr, 'sty') ?? 'i'] ?? 'italic';
        return letters(t, kind, kind === 'normal');
      }
      case 'm:f': {
        const type = val(pr, 'type') ?? 'bar', a = arg(p, 'num'), b = arg(p, 'den');
        if (type === 'lin' || type === 'skw') { if (type === 'skw') lose(say('import.slanted-fraction')); return [el('mrow', [a, token('mo', '/'), b])]; }
        return [el('mfrac', [a, b], type === 'noBar' ? { linethickness: '0' } : undefined)];
      }
      case 'm:sSup': return [el('msup', [arg(p, 'e'), arg(p, 'sup')])];
      case 'm:sSub': return [el('msub', [arg(p, 'e'), arg(p, 'sub')])];
      case 'm:sSubSup': return [el('msubsup', [arg(p, 'e'), arg(p, 'sub'), arg(p, 'sup')])];
      case 'm:sPre': return [el('mmultiscripts', [arg(p, 'e'), el('mprescripts', []), arg(p, 'sub'), arg(p, 'sup')])];
      case 'm:rad': { const deg = kid(p, 'm:deg'), e = inside(kid(p, 'm:e')); return [on(pr, 'degHide') || !deg || !inside(deg).length ? el('msqrt', e) : el('mroot', [row(e), row(inside(deg))])]; }
      case 'm:d': {
        const still = pr && kid(pr, 'm:grow') && !on(pr, 'grow') ? { stretchy: 'false' } : undefined, sep = val(pr, 'sepChr') ?? '|', a = val(pr, 'begChr') ?? '(', z = val(pr, 'endChr') ?? ')';
        const es = p.kids.filter((k) => k.name === 'm:e').map((k) => row(inside(k)));
        return [el('mrow', [...(a ? [token('mo', a, { form: 'prefix', ...still })] : []), ...es.flatMap((e, i) => (i && sep ? [token('mo', sep, { ...(/[|‖∣]/.test(sep) ? { stretchy: 'true' } : {}) }), e] : [e])), ...(z ? [token('mo', z, { form: 'postfix', ...still })] : [])])];
      }
      case 'm:nary': {
        const c = val(pr, 'chr') || '∫', at = val(pr, 'limLoc') ?? (INTS.test(c) ? 'subSup' : 'undOvr'), sub = on(pr, 'subHide') ? [] : inside(kid(p, 'm:sub')), sup = on(pr, 'supHide') ? [] : inside(kid(p, 'm:sup')), under = at === 'undOvr';
        const op = token('mo', c), e = inside(kid(p, 'm:e'));
        const [B, P, BP] = under ? ['munder', 'mover', 'munderover'] : ['msub', 'msup', 'msubsup'];
        const big = sub.length && sup.length ? el(BP, [op, row(sub), row(sup)]) : sub.length ? el(B, [op, row(sub)]) : sup.length ? el(P, [op, row(sup)]) : op;
        return [el('mrow', [big, row(e)])];
      }
      case 'm:func': {
        const name = inside(kid(p, 'm:fName')), e = arg(p, 'e');
        // A name with something under it (lim) has it beside it in a line of text.
        const say = (m: MathEl): MathEl => (/^m(under|over|underover)$/.test(m.tag) && m.kids[0]?.tag === 'mi' ? { ...m, kids: [token('mo', m.kids[0].text!, { movablelimits: 'true', lspace: '0', rspace: '0.1667em' }), ...m.kids.slice(1)] } : m);
        return [...name.map(say), token('mo', '\u2061'), ...(e.tag === 'mrow' && !/^[([{|]/.test(e.kids[0]?.text ?? '') ? [el('mspace', [], { width: '0.1667em' }), e] : e.tag === 'mrow' ? [e] : [el('mspace', [], { width: '0.1667em' }), e])];
      }
      case 'm:limLow': return [el('munder', [arg(p, 'e'), arg(p, 'lim')])];
      case 'm:limUpp': return [el('mover', [arg(p, 'e'), arg(p, 'lim')])];
      case 'm:acc': { const c = val(pr, 'chr') ?? '\u0302', s = ACCENTS.find(([w]) => w === c)?.[1] ?? c; return [el('mover', [arg(p, 'e'), token('mo', s)], { accent: 'true' })]; }
      case 'm:bar': return [val(pr, 'pos') === 'top' ? el('mover', [arg(p, 'e'), token('mo', '¯')], { accent: 'true' }) : el('munder', [arg(p, 'e'), token('mo', '_')], { accentunder: 'true' })];
      case 'm:groupChr': { const c = val(pr, 'chr') ?? '⏟', top = val(pr, 'pos') === 'top'; return [c ? el(top ? 'mover' : 'munder', [arg(p, 'e'), token('mo', c)]) : arg(p, 'e')]; }
      case 'm:m': {
        const js = kid(pr, 'm:mcs')?.kids.flatMap((mc) => { const q = kid(mc, 'm:mcPr'); return Array.from({ length: Math.min(64, +(val(q, 'count') ?? 1) || 1) }, () => val(q, 'mcJc') ?? 'center'); }) ?? [];
        return [el('mtable', p.kids.filter((k) => k.name === 'm:mr').map((r) => el('mtr', r.kids.filter((k) => k.name === 'm:e').map((c) => el('mtd', inside(c))))), js.some((j) => j !== 'center') ? { columnalign: js.join(' ') } : undefined)];
      }
      case 'm:eqArr': {
        // The lines meet at the signs Word keeps as & in the text.
        const rows = p.kids.filter((k) => k.name === 'm:e').map((e) => { const cells: MathEl[][] = [[]]; for (const m of inside(e)) if (m.text === '&') cells.push([]); else cells[cells.length - 1].push(m); return cells; }), n = Math.max(1, ...rows.map((r) => r.length));
        return [el('mtable', rows.map((r) => el('mtr', r.map((c) => el('mtd', c)))), { columnalign: n > 1 ? Array.from({ length: n }, (_, i) => (i % 2 ? 'left' : 'right')).join(' ') : 'left', displaystyle: 'true' })];
      }
      case 'm:borderBox': { const hide = (['top', 'bottom', 'left', 'right'] as const).filter((s) => !on(pr, `hide${{ top: 'Top', bottom: 'Bot', left: 'Left', right: 'Right' }[s]}`)); return [el('menclose', inside(kid(p, 'm:e')), { notation: hide.length === 4 ? 'box' : hide.join(' ') })]; }
      case 'm:phant': return [kid(pr, 'm:show') && !on(pr, 'show') ? el('mphantom', inside(kid(p, 'm:e'))) : el('mpadded', inside(kid(p, 'm:e')), { ...(on(pr, 'zeroWid') ? { width: '0' } : {}), ...(on(pr, 'zeroAsc') ? { height: '0' } : {}), ...(on(pr, 'zeroDesc') ? { depth: '0' } : {}) })];
      case 'm:box': case 'm:e': case 'w:ins': case 'w:smartTag': case 'w:sdt': case 'w:sdtContent': case 'w:hyperlink': return [row(inside(kid(p, 'm:e') ?? p))];
      case 'w:del': case 'w:sdtPr': case 'm:ctrlPr': return [];
      default: if (!/^(w:|m:\w+Pr$)/.test(p.name)) lose(say('import.equation-part', { name: p.name })); return [];
    }
  }
  return el('math', inside(x), display ? { displaystyle: 'true' } : undefined);
}

export interface Maths { list: MathEl[]; lost: Map<string, number> }
/** Every equation of the file, and a sign in the place of each. */
export function mathsOut(zip: Zip): Maths {
  const out: Maths = { list: [], lost: new Map() }, lose = (w: string) => out.lost.set(w, (out.lost.get(w) ?? 0) + 1);
  const along = /<m:defJc m:val="(\w+)"/.exec(zip.text('word/settings.xml') ?? '')?.[1] ?? 'centerGroup';
  for (const name of zip.names.filter((n) => /^word\/(document|footnotes|endnotes|header\d*|footer\d*)\.xml$/.test(n))) {
    let xml = zip.text(name)!;
    if (!xml.includes('<m:oMath')) continue;
    const sign = (part: string, display: boolean) => {
      const x = treeOf(part).kids[0], m = mathOf(x, part, display, lose);
      // Its size and color are those of its first letters; the font is its own, and that of the line is the one Word keeps for other scripts.
      const own = /<w:rPr>([\s\S]*?)<\/w:rPr>/.exec(part)?.[1] ?? '', font = /<w:rFonts [^>]*w:cs="([^"]+)"/.exec(own)?.[1];
      const look = (font && font !== 'Cambria Math' ? `<w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:cs="${font}"/>` : '') + (own.match(/<w:(?:sz|szCs|color|lang)(?: [^>]*)?\/>/g) ?? []).join('');
      if (!m.kids.length) return '';
      return `<w:r>${look && `<w:rPr>${look}</w:rPr>`}<w:t>${OPEN}${out.list.push(m) - 1}${CLOSE}</w:t></w:r>`;
    };
    xml = xml.replace(/<w:p(?: [^>]*)?>(?:(?!<w:p[ >])[\s\S])*?<m:oMathPara[ >][\s\S]*?<\/w:p>/g, (p) => {
      let jc = along;
      const parts = p.split(/(<m:oMathPara(?: [^>]*)?>[\s\S]*?<\/m:oMathPara>)/), text = (t: string) => /<w:t[ >]|<w:drawing|<w:pict|<w:object|Reference /.test(t), alone = !parts.some((t, i) => !(i % 2) && text(t));
      const said = parts.map((t, i) => {
        if (!(i % 2)) return t;
        jc = /<m:oMathParaPr>[\s\S]*?<m:jc m:val="(\w+)"/.exec(t)?.[1] ?? jc;
        const all = [...t.matchAll(/<m:oMath(?: [^>]*)?>[\s\S]*?<\/m:oMath>/g)].map((m) => sign(m[0], true)).filter(Boolean).join('<w:r><w:br/></w:r>');
        // It has a line of its own among words.
        return `${parts.slice(0, i).some((x, k) => k % 2 || text(x)) ? '<w:r><w:br/></w:r>' : ''}${all}${parts.slice(i + 1).some((x, k) => !(k % 2) && text(x)) ? '<w:r><w:br/></w:r>' : ''}`;
      }).join('');
      if (!alone) return said;
      const pPr = /<w:pPr>[\s\S]*?<\/w:pPr>/.exec(said)?.[0];
      // An equation's sides are the page's; a paragraph's, in Word, are those of its direction.
      const how = /^center/.test(jc) ? 'center' : jc === 'right' ? 'pageRight' : 'pageLeft';
      return pPr ? said.replace(pPr, () => pPr.replace(/<w:jc [^>]*\/>/, '').replace('<w:pPr>', `<w:pPr><w:jc w:val="${how}"/>`)) : said.replace(/^(<w:p(?: [^>]*)?>)/, `$1<w:pPr><w:jc w:val="${how}"/></w:pPr>`);
    });
    xml = xml.replace(/<m:oMath(?: [^>]*)?>[\s\S]*?<\/m:oMath>/g, (m) => sign(m, false));
    zip.set(name, xml);
  }
  return out;
}
/** The equations back in the document, once it is HTML. */
export const mathsIn = (html: string, m: Maths): string => html.replace(/\ue040(\d+)\ue041/g, (_all, k: string) => mathHtml(m.list[+k])).replace(/[\ue040\ue041]/g, '');

// ---- To Word -----------------------------------------------------------------------------

const STY: Partial<Record<Variant, [string, string?]>> = { normal: ['p'], bold: ['b'], italic: ['i'], 'bold-italic': ['bi'], script: ['p', 'script'], 'bold-script': ['b', 'script'], fraktur: ['p', 'fraktur'], 'bold-fraktur': ['b', 'fraktur'], 'double-struck': ['p', 'double-struck'], 'sans-serif': ['p', 'sans-serif'], 'bold-sans-serif': ['b', 'sans-serif'], 'sans-serif-italic': ['i', 'sans-serif'], 'sans-serif-bold-italic': ['bi', 'sans-serif'], monospace: ['p', 'monospace'] };
/** An equation as `m:oMath`. `rPr`: the properties of its letters, as in any run. */
export function ommlOf(math: MathEl, rPr: string): string {
  const font = /<w:rFonts [^>]*w:ascii="([^"]+)"/.exec(rPr)?.[1];
  const w = `<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"${font ? ` w:cs="${font}"` : ''}/>${rPr.replace(/<\/?w:rPr>|<w:rFonts [^>]*\/>|<w:(?:b|bCs|i|iCs)(?: [^>]*)?\/>/g, '')}</w:rPr>`;
  const r = (t: string, sty: string, scr?: string) => (t ? `<m:r><m:rPr>${scr ? `<m:scr m:val="${scr}"/>` : ''}<m:sty m:val="${sty}"/></m:rPr>${w}<m:t xml:space="preserve">${esc(t)}</m:t></m:r>` : '');
  const ctrl = `<m:ctrlPr>${w}</m:ctrlPr>`, v = (name: string, x: string) => `<m:${name} m:val="${esc(x)}"/>`, box = (name: string, pr: string, inner: string) => `<m:${name}><m:${name}Pr>${pr}${ctrl}</m:${name}Pr>${inner}</m:${name}>`, a = (name: string, x: MathEl | undefined) => `<m:${name}>${x ? one(x) : ''}</m:${name}>`;
  const letters = (m: MathEl) => {
    let out = '', t = '', was = '';
    const plain = [...(m.text ?? '')].length > 1 || m.attrs?.mathvariant === 'normal';
    for (const c of m.text ?? '') {
      const p = plainLetter(c.codePointAt(0)!), [sty, scr] = p ? STY[p.kind]! : [plain ? 'p' : 'i'], key = `${sty} ${scr ?? ''}`;
      if (t && key !== was) { out += r(t, was.split(' ')[0], was.split(' ')[1] || undefined); t = ''; }
      t += p ? String.fromCodePoint(p.cp) : c; was = key;
    }
    return out + (t ? r(t, was.split(' ')[0], was.split(' ')[1] || undefined) : '');
  };
  const big = (m: MathEl | undefined): { c: string; sub?: MathEl; sup?: MathEl; under: boolean } | null => {
    if (!m) return null;
    if (m.tag === 'mo') return BIG.test(m.text ?? '') ? { c: m.text!, under: false } : null;
    const t = m.kids[0]?.tag === 'mo' ? m.kids[0].text ?? '' : '';
    if (!BIG.test(t) || !/^m(sub|sup|subsup|under|over|underover)$/.test(m.tag)) return null;
    const two = /^m(subsup|underover)$/.test(m.tag), low = two || /^m(sub|under)$/.test(m.tag);
    return { c: t, under: /under|over/.test(m.tag), ...(low ? { sub: m.kids[1] } : {}), ...(two ? { sup: m.kids[2] } : low ? {} : { sup: m.kids[1] }) };
  };
  const nary = (n: NonNullable<ReturnType<typeof big>>, e: string) => box('nary', `${v('chr', n.c)}${v('limLoc', n.under ? 'undOvr' : 'subSup')}${n.sub ? '' : v('subHide', '1')}${n.sup ? '' : v('supHide', '1')}`, `${a('sub', n.sub)}${a('sup', n.sup)}<m:e>${e}</m:e>`);
  const FENCE = /^[([{⟨⌊⌈|‖⟦)\]}⟩⌋⌉⟧]$/;
  function list(k: MathEl[]): string {
    let out = '';
    for (let i = 0; i < k.length; i++) {
      const n = big(k[i]);
      if (n) { out += nary(n, k[i + 1] ? one(k[i + 1]) : ''); i++; continue; }
      // A name, and what it is the name of.
      if (k[i + 1]?.text === '\u2061') { let j = i + 2; while (k[j]?.tag === 'mspace') j++; out += box('func', '', `<m:fName>${one(k[i])}</m:fName><m:e>${k[j] ? one(k[j]) : ''}</m:e>`); i = j; continue; }
      out += one(k[i]);
    }
    return out;
  }
  function one(m: MathEl): string {
    const k = m.kids;
    switch (m.tag) {
      case 'mi': return letters(m);
      case 'mn': return letters({ ...m, attrs: { mathvariant: 'normal' } });
      case 'mo': return r((m.text ?? '').replace(/[\u2062-\u2064]/g, ''), 'p');
      case 'mtext': case 'ms': return m.text ? `<m:r><m:rPr><m:nor/></m:rPr>${w}<m:t xml:space="preserve">${esc(m.text.replace(/\u00a0/g, ' '))}</m:t></m:r>` : '';
      case 'mspace': { const n = parseFloat(m.attrs?.width ?? '0'); return n > 0 ? r(n >= 1.9 ? '\u2003\u2003' : n >= 0.9 ? '\u2003' : n >= 0.45 ? '\u2002' : n >= 0.3 ? '\u2004' : n >= 0.24 ? '\u2005' : n >= 0.2 ? '\u205f' : n >= 0.12 ? '\u2009' : '\u200a', 'p') : ''; }
      case 'mfrac': return box('f', /^0/.test(m.attrs?.linethickness ?? '') ? v('type', 'noBar') : '', a('num', k[0]) + a('den', k[1]));
      case 'msqrt': return box('rad', v('degHide', '1'), `<m:deg/><m:e>${list(k)}</m:e>`);
      case 'mroot': return box('rad', '', a('deg', k[1]) + a('e', k[0]));
      case 'msub': case 'msup': case 'msubsup': case 'munder': case 'mover': case 'munderover': {
        const n = big(m);
        if (n) return nary(n, '');
        if (m.tag === 'msub') return box('sSub', '', a('e', k[0]) + a('sub', k[1]));
        if (m.tag === 'msup') return box('sSup', '', a('e', k[0]) + a('sup', k[1]));
        if (m.tag === 'msubsup') return box('sSubSup', '', a('e', k[0]) + a('sub', k[1]) + a('sup', k[2]));
        const t = k[1]?.tag === 'mo' ? k[1].text ?? '' : '', c = [...t].length === 1;
        // The name of a limit is upright letters, as the names of functions are.
        const base = k[0]?.tag === 'mo' && /^\p{L}/u.test(k[0].text ?? '') ? token('mi', k[0].text!, { mathvariant: 'normal' }) : k[0];
        if (m.tag === 'mover') {
          if (c && m.attrs?.accent === 'true') return /[¯‾]/.test(t) ? box('bar', v('pos', 'top'), a('e', base)) : box('acc', v('chr', ACCENTS.find(([, s]) => s === t)?.[0] ?? t), a('e', base));
          if (c && /[⏞⎴→←↔⇒⇐⇔]/.test(t)) return box('groupChr', v('chr', t) + v('pos', 'top') + v('vertJc', 'bot'), a('e', base));
          return box('limUpp', '', a('e', base) + a('lim', k[1]));
        }
        if (m.tag === 'munder') {
          if (c && /[_\u0332]/.test(t)) return box('bar', v('pos', 'bot'), a('e', base));
          if (c && /[⏟⎵→←↔⇒⇐⇔]/.test(t)) return box('groupChr', v('chr', t), a('e', base));
          return box('limLow', '', a('e', base) + a('lim', k[1]));
        }
        return box('limUpp', '', `<m:e>${box('limLow', '', a('e', base) + a('lim', k[1]))}</m:e>${a('lim', k[2])}`);
      }
      case 'mmultiscripts': {
        const cut = k.findIndex((x) => x.tag === 'mprescripts'), post = k.slice(1, cut < 0 ? undefined : cut), pre = cut < 0 ? [] : k.slice(cut + 1), base = post.length ? one(el('msubsup', [k[0], post[0], post[1] ?? el('mrow', [])])) : one(k[0]);
        return pre.length ? box('sPre', '', `${a('sub', pre[0])}${a('sup', pre[1])}<m:e>${base}</m:e>`) : base;
      }
      case 'mtable': {
        const al = (m.attrs?.columnalign ?? '').split(/\s+/).filter(Boolean), rows = k.filter((x) => x.tag === 'mtr'), n = Math.max(1, ...rows.map((x) => x.kids.length));
        if (m.attrs?.displaystyle === 'true' || (al[0] === 'left' && n === 1)) return box('eqArr', '', rows.map((x) => `<m:e>${x.kids.map((c) => list(c.kids)).join(r('&', 'p'))}</m:e>`).join(''));
        const cols = Array.from({ length: n }, (_, i) => al[Math.min(i, al.length - 1)] ?? 'center'), mcs = cols.reduce<[string, number][]>((o, c) => { if (o.length && o[o.length - 1][0] === c) o[o.length - 1][1]++; else o.push([c, 1]); return o; }, []);
        return box('m', `<m:mcs>${mcs.map(([c, q]) => `<m:mc><m:mcPr>${v('count', String(q))}${v('mcJc', c)}</m:mcPr></m:mc>`).join('')}</m:mcs>`, rows.map((x) => `<m:mr>${Array.from({ length: n }, (_, i) => `<m:e>${x.kids[i] ? list(x.kids[i].kids) : ''}</m:e>`).join('')}</m:mr>`).join(''));
      }
      case 'menclose': { const how = m.attrs?.notation ?? 'box'; return box('borderBox', /box/.test(how) ? '' : (['Top', 'Bot', 'Left', 'Right'] as const).filter((s) => !how.includes({ Top: 'top', Bot: 'bottom', Left: 'left', Right: 'right' }[s])).map((s) => v(`hide${s}`, '1')).join(''), `<m:e>${list(k)}</m:e>`); }
      case 'mphantom': return box('phant', v('show', '0'), `<m:e>${list(k)}</m:e>`);
      case 'mpadded': return box('phant', `${m.attrs?.width === '0' ? v('zeroWid', '1') : ''}${m.attrs?.height === '0' ? v('zeroAsc', '1') : ''}${m.attrs?.depth === '0' ? v('zeroDesc', '1') : ''}`, `<m:e>${list(k)}</m:e>`);
      case 'semantics': return one(k[0]);
      case 'annotation': case 'annotation-xml': case 'mprescripts': return '';
      default: {
        // A row between two brackets, or with one: Word's own delimiters, which grow.
        const x = k[0], z = k[k.length - 1], fence = (q: MathEl | undefined, f: string) => q?.tag === 'mo' && FENCE.test(q.text ?? '') && q.attrs?.form === f, open = fence(x, 'prefix'), close = k.length > 1 && fence(z, 'postfix');
        if (m.tag === 'mrow' && (open || close)) {
          const inner = k.slice(open ? 1 : 0, close ? -1 : undefined), sep = inner.find((q) => q.tag === 'mo' && q.attrs?.stretchy === 'true')?.text, parts: MathEl[][] = [[]];
          for (const q of inner) if (sep && q.tag === 'mo' && q.text === sep && q.attrs?.stretchy === 'true') parts.push([]); else parts[parts.length - 1].push(q);
          return box('d', `${v('begChr', open ? x.text! : '')}${sep ? v('sepChr', sep) : ''}${v('endChr', close ? z.text! : '')}${(open ? x : z).attrs?.stretchy === 'false' ? v('grow', '0') : ''}`, parts.map((q) => `<m:e>${list(q)}</m:e>`).join(''));
        }
        return list(k);
      }
    }
  }
  return `<m:oMath>${list(math.kids)}</m:oMath>`;
}
