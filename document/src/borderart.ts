// A row of small drawings, or a line of two widths, around a page.
// All of them are drawn here, in one color; each is a square as wide as the border.
import type { CellBorder } from './model';
import { pathSteps, type Step } from './svg';

export const BORDER_ARTS = ['squares', 'checks', 'diamonds', 'dots', 'stars', 'hearts', 'flowers', 'triangles', 'zigzag', 'waves', 'thick-thin', 'thin-thick'] as const;
export type BorderArt = (typeof BORDER_ARTS)[number];
export const isBorderArt = (v: string): v is BorderArt => (BORDER_ARTS as readonly string[]).includes(v);

const ring = (x: number, y: number, r: number) => `M${x - r} ${y}A${r} ${r} 0 0 1 ${x + r} ${y}A${r} ${r} 0 0 1 ${x - r} ${y}Z`;
const star = `M${Array.from({ length: 10 }, (_, i) => { const r = i % 2 ? 0.19 : 0.46, a = (i * Math.PI) / 5; return `${0.5 + r * Math.sin(a)} ${0.52 - r * Math.cos(a)}`; }).join('L')}Z`;
/** One drawing in a square of 1, as it stands along the top, its outside up; `corner`: another at the corners, as at the top left. */
const TILES: Record<Exclude<BorderArt, 'thick-thin' | 'thin-thick'>, { side: string; corner?: string }> = {
  squares: { side: 'M.12 .12H.88V.88H.12Z' },
  checks: { side: 'M0 0H.5V.5H0ZM.5 .5H1V1H.5Z' },
  diamonds: { side: 'M.5 .04L.96 .5L.5 .96L.04 .5Z' },
  dots: { side: ring(0.5, 0.5, 0.32) },
  stars: { side: star },
  hearts: { side: 'M.5 .92C.1 .62 .04 .42 .06 .3C.1 .08 .4 .06 .5 .3C.6 .06 .9 .08 .94 .3C.96 .42 .9 .62 .5 .92Z' },
  flowers: { side: [0, 1, 2, 3, 4].map((i) => { const a = (i * 2 * Math.PI) / 5; return ring(0.5 + 0.26 * Math.sin(a), 0.5 - 0.26 * Math.cos(a), 0.17); }).join('') },
  triangles: { side: 'M.5 .08L.96 .92H.04Z', corner: 'M.08 .08L.96 .3L.3 .96Z' },
  zigzag: { side: 'M0 .62L.5 .12L1 .62V.88L.5 .38L0 .88Z', corner: 'M.12 1V.12H1V.38H.38V1Z' },
  waves: { side: 'M0 .5C.2 .1 .3 .1 .5 .5S.8 .9 1 .5V.7C.8 1.1 .7 1.1 .5 .7S.2 .3 0 .7Z', corner: 'M.5 1C.4 .6 .6 .4 1 .5V.7C.75 .6 .6 .75 .7 1Z' },
};
const memo = new Map<string, Step[]>();
const stepsOf = (d: string) => memo.get(d) ?? (memo.set(d, pathSteps(d)), memo.get(d)!);

type Sides = Partial<Record<'top' | 'right' | 'bottom' | 'left', CellBorder>>;
/** What is drawn inside a box `width` by `height`, by color: filled. */
export function borderArt(b: Sides, width: number, height: number): { color: string; steps: Step[] }[] {
  const out = new Map<string, Step[]>(), add = (color: string, steps: Step[]) => { const all = out.get(color); if (all) all.push(...steps); else out.set(color, [...steps]); };
  const w = (k: keyof Sides) => b[k]?.width ?? 0;
  // One square: turned by quarters about its middle.
  const tile = (d: string, turns: number, x: number, y: number, sx: number, sy: number) => stepsOf(d).map((s) => {
    const r = [s[0]] as unknown as Step;
    for (let i = 1; i < s.length; i += 2) { let u = (s[i] as number) - 0.5, v = (s[i + 1] as number) - 0.5; for (let t = 0; t < turns; t++) [u, v] = [-v, u]; (r as unknown[]).push(x + (u + 0.5) * sx, y + (v + 0.5) * sy); }
    return r;
  });
  const order = ['top', 'right', 'bottom', 'left'] as const;
  order.forEach((k, n) => {
    const s = b[k];
    if (!s?.art) return;
    if (s.art === 'thick-thin' || s.art === 'thin-thick') {
      // Two lines, meeting those of the next side on the diagonal.
      for (const [from, to] of s.art === 'thick-thin' ? [[0, 0.6], [0.8, 1]] : [[0, 0.2], [0.4, 1]]) {
        const at = (f: number) => ({ x0: w('left') * f, y0: w('top') * f, x1: width - w('right') * f, y1: height - w('bottom') * f }), ends = (e: ReturnType<typeof at>): [number, number, number, number] => (k === 'top' ? [e.x0, e.y0, e.x1, e.y0] : k === 'right' ? [e.x1, e.y0, e.x1, e.y1] : k === 'bottom' ? [e.x1, e.y1, e.x0, e.y1] : [e.x0, e.y1, e.x0, e.y0]);
        const a = ends(at(from)), z = ends(at(to));
        add(s.color, [['M', a[0], a[1]], ['L', a[2], a[3]], ['L', z[2], z[3]], ['L', z[0], z[1]], ['Z']]);
      }
      return;
    }
    const { side, corner = side } = TILES[s.art], next = order[(n + 1) % 4], prev = order[(n + 3) % 4], size = s.width, across = k === 'top' || k === 'bottom', whole = across ? width : height;
    // Each side draws the corner it starts from, going round as a clock does.
    const from = b[prev]?.art ? size : w(prev), room = whole - from - (b[next]?.art ? size : w(next)), many = Math.max(1, Math.round(room / size)), step = room / many;
    const put = (d: string, along: number, long: number) => add(s.color, k === 'top' ? tile(d, 0, along, 0, long, size) : k === 'right' ? tile(d, 1, width - size, along, size, long) : k === 'bottom' ? tile(d, 2, width - along - long, height - size, long, size) : tile(d, 3, 0, height - along - long, size, long));
    if (b[prev]?.art) put(corner, 0, size);
    for (let i = 0; i < many; i++) put(side, from + i * step, step);
  });
  return [...out].map(([color, steps]) => ({ color, steps }));
}
