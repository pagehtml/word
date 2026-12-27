// Strings in CSS (CSS Syntax 3, §4.3.5): where one ends, and what it says. A backslash keeps the
// character after it, so `"a \" b"` is one string. All that reads CSS asks here.

/** Past the string that opens at `i`; the end of the text when it is not closed. By its next quote, and not letter by letter: a font in a url() has millions. */
export function pastString(css: string, i: number): number {
  for (let e = css.indexOf(css[i], i + 1); e >= 0; e = css.indexOf(css[i], e + 1)) {
    let kept = 0;
    while (css[e - 1 - kept] === '\\' && e - 1 - kept > i) kept++;
    if (kept % 2 === 0) return e + 1;
  }
  return css.length;
}

/** The first of `chars` at `from` or after it that is in no string, or -1. */
export function seek(css: string, from: number, chars: string): number {
  for (let i = from; i < css.length;) {
    const c = css[i];
    if (chars.includes(c)) return i;
    i = c === '"' || c === "'" ? pastString(css, i) : c === '\\' ? i + 2 : i + 1;
  }
  return -1;
}

/** CSS with no comments. What looks like one inside a string is the string's. */
export function uncommented(css: string, spaces = false): string {
  if (!css.includes('/*')) return css;
  const re = /["']|\/\*/g;
  let out = '', from = 0;
  for (let m = re.exec(css); m; m = re.exec(css)) {
    if (m[0] !== '/*') { const e = pastString(css, m.index); if (e < css.length || css[e - 1] === m[0]) re.lastIndex = e; continue; }
    const e = css.indexOf('*/', m.index + 2);
    if (e < 0) break;
    out += css.slice(from, m.index) + (spaces ? ' '.repeat(e + 2 - m.index) : '');
    from = re.lastIndex = e + 2;
  }
  return out + css.slice(from);
}

/** The parts of a value between `sep`s that stand in no string and no brackets. */
export function splitCss(v: string, sep: string): string[] {
  const out: string[] = [];
  let depth = 0, start = 0;
  for (let i = 0; i < v.length;) {
    const c = v[i];
    if (c === '"' || c === "'") { i = pastString(v, i); continue; }
    if (c === '\\') { i += 2; continue; }
    if (c === '(' || c === '[') depth++;
    else if (c === ')' || c === ']') depth--;
    else if (c === sep && depth === 0) { out.push(v.slice(start, i)); start = i + 1; }
    i++;
  }
  out.push(v.slice(start));
  return out;
}

/** The text of a value: the quotes off when it has them, and what is written with a backslash as it reads. A backslash at the end of a line joins it to the next. */
export function unquote(v: string): string {
  const s = v.length > 1 && (v[0] === '"' || v[0] === "'") && v.endsWith(v[0]) ? v.slice(1, -1) : v;
  return s.replace(/\\(?:([0-9a-fA-F]{1,6})\s?|(\r\n|[\n\r\f])|([\s\S]))/g, (_, hex: string | undefined, line: string | undefined, c: string | undefined) => {
    if (hex === undefined) return line ? '' : c ?? '';
    const n = parseInt(hex, 16);
    return n && n <= 0x10ffff && !(n >= 0xd800 && n < 0xe000) ? String.fromCodePoint(n) : '\ufffd';
  });
}

/** A text as a value, whatever is in it: what could end the string, the rule or the sheet is written by its number. */
export const quoted = (t: string) => `"${t.replace(/["'\\<>{};@\n\r\f/*]/g, (c) => `\\${c.charCodeAt(0).toString(16)} `)}"`;

/** `font-family`: its names, in order. */
export const familiesOf = (v: string): string[] => splitCss(v, ',').map((f) => unquote(f.trim())).filter(Boolean);
