// The colors a file may write: hex, rgb(), hsl() and the names of
// CSS Color 4. One reader for the check, the PDF and Word.

/** Its channels, 0 to 1. */
export interface ColorParts { r: number; g: number; b: number; a: number }

const TABLE = 'aliceblue f0f8ff antiquewhite faebd7 aqua 00ffff aquamarine 7fffd4 azure f0ffff beige f5f5dc bisque ffe4c4 black 000000 blanchedalmond ffebcd blue 0000ff blueviolet 8a2be2 brown a52a2a burlywood deb887 cadetblue 5f9ea0 chartreuse 7fff00 chocolate d2691e coral ff7f50 cornflowerblue 6495ed cornsilk fff8dc crimson dc143c cyan 00ffff darkblue 00008b darkcyan 008b8b darkgoldenrod b8860b darkgray a9a9a9 darkgreen 006400 darkgrey a9a9a9 darkkhaki bdb76b darkmagenta 8b008b darkolivegreen 556b2f darkorange ff8c00 darkorchid 9932cc darkred 8b0000 darksalmon e9967a darkseagreen 8fbc8f darkslateblue 483d8b darkslategray 2f4f4f darkslategrey 2f4f4f darkturquoise 00ced1 darkviolet 9400d3 deeppink ff1493 deepskyblue 00bfff dimgray 696969 dimgrey 696969 dodgerblue 1e90ff firebrick b22222 floralwhite fffaf0 forestgreen 228b22 fuchsia ff00ff gainsboro dcdcdc ghostwhite f8f8ff gold ffd700 goldenrod daa520 gray 808080 green 008000 greenyellow adff2f grey 808080 honeydew f0fff0 hotpink ff69b4 indianred cd5c5c indigo 4b0082 ivory fffff0 khaki f0e68c lavender e6e6fa lavenderblush fff0f5 lawngreen 7cfc00 lemonchiffon fffacd lightblue add8e6 lightcoral f08080 lightcyan e0ffff lightgoldenrodyellow fafad2 lightgray d3d3d3 lightgreen 90ee90 lightgrey d3d3d3 lightpink ffb6c1 lightsalmon ffa07a lightseagreen 20b2aa lightskyblue 87cefa lightslategray 778899 lightslategrey 778899 lightsteelblue b0c4de lightyellow ffffe0 lime 00ff00 limegreen 32cd32 linen faf0e6 magenta ff00ff maroon 800000 mediumaquamarine 66cdaa mediumblue 0000cd mediumorchid ba55d3 mediumpurple 9370db mediumseagreen 3cb371 mediumslateblue 7b68ee mediumspringgreen 00fa9a mediumturquoise 48d1cc mediumvioletred c71585 midnightblue 191970 mintcream f5fffa mistyrose ffe4e1 moccasin ffe4b5 navajowhite ffdead navy 000080 oldlace fdf5e6 olive 808000 olivedrab 6b8e23 orange ffa500 orangered ff4500 orchid da70d6 palegoldenrod eee8aa palegreen 98fb98 paleturquoise afeeee palevioletred db7093 papayawhip ffefd5 peachpuff ffdab9 peru cd853f pink ffc0cb plum dda0dd powderblue b0e0e6 purple 800080 rebeccapurple 663399 red ff0000 rosybrown bc8f8f royalblue 4169e1 saddlebrown 8b4513 salmon fa8072 sandybrown f4a460 seagreen 2e8b57 seashell fff5ee sienna a0522d silver c0c0c0 skyblue 87ceeb slateblue 6a5acd slategray 708090 slategrey 708090 snow fffafa springgreen 00ff7f steelblue 4682b4 tan d2b48c teal 008080 thistle d8bfd8 tomato ff6347 turquoise 40e0d0 violet ee82ee wheat f5deb3 white ffffff whitesmoke f5f5f5 yellow ffff00 yellowgreen 9acd32'.split(' ');
/** Every named color of CSS, and its digits. */
export const COLOR_NAMES: ReadonlyMap<string, string> = new Map(TABLE.flatMap((x, i) => (i % 2 ? [] : [[x, TABLE[i + 1]] as const])));

const within = (x: number) => Math.min(1, Math.max(0, x));
const TURN: Record<string, number> = { '': 360, deg: 360, grad: 400, rad: 2 * Math.PI, turn: 1 };

/** A color as its channels; null for what is not one (`transparent` is black that covers nothing). A color of the theme comes with its value: `var(--pagehtml-theme-accent-1,#4472c4)`. */
export function colorParts(css: string | undefined): ColorParts | null {
  const v = (css ?? '').trim().toLowerCase().replace(/^var\(--[\w-]+,\s*(.*)\)$/, '$1');
  if (v === 'transparent') return { r: 0, g: 0, b: 0, a: 0 };
  let hex = COLOR_NAMES.get(v) ?? /^#([0-9a-f]{3,4}|[0-9a-f]{6}|[0-9a-f]{8})$/.exec(v)?.[1];
  if (hex) {
    if (hex.length < 5) hex = [...hex].map((c) => c + c).join('');
    const [r, g, b, a = 1] = hex.match(/../g)!.map((x) => parseInt(x, 16) / 255);
    return { r, g, b, a };
  }
  const m = /^(rgb|hsl)a?\((.*)\)$/.exec(v), said = m && m[2].trim().split(/\s*[,/]\s*|\s+/);
  if (!m || (said!.length !== 3 && said!.length !== 4)) return null;
  const read = said!.map((s) => { if (s === 'none') return { n: 0, unit: '' }; const x = /^([+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?)(%|deg|grad|rad|turn)?$/.exec(s); return x && { n: +x[1], unit: x[2] ?? '' }; });
  if (read.some((x, i) => !x || (x.unit && x.unit !== '%' && !(i === 0 && m[1] === 'hsl')))) return null;
  const [x, y, z, w] = read as { n: number; unit: string }[];
  const a = w ? within(w.unit ? w.n / 100 : w.n) : 1;
  if (m[1] === 'rgb') { const ch = (c: { n: number; unit: string }) => within(c.n / (c.unit ? 100 : 255)); return { r: ch(x), g: ch(y), b: ch(z), a }; }
  if (x.unit === '%') return null;
  const h = (((x.n / TURN[x.unit]) % 1) + 1) % 1 * 12, s = within(y.n / 100), l = within(z.n / 100), k = s * Math.min(l, 1 - l);
  // CSS Color 4, §7.1.
  const at = (n: number) => { const t = (n + h) % 12; return l - k * Math.max(-1, Math.min(t - 3, 9 - t, 1)); };
  return { r: at(0), g: at(8), b: at(4), a };
}
