// The inks a color of the document is printed with: `:root { --pagehtml-ink-e3000f:
// device-cmyk(0 1 1 0) }` says it of #e3000f wherever it is. On a screen the color is what it is.
import { parseDeclarations, topRules } from './css';
import { uncommented } from './cssstring';

/** Cyan, magenta, yellow and black, 0–1. */
export type InkMix = [number, number, number, number];
const NAME = /^--pagehtml-ink-([0-9a-f]{6})$/;

/** `device-cmyk(0 1 1 0)`, in numbers or percents (CSS Color 5, §7). Null: it is not that. */
export function inkMix(v: string): InkMix | null {
  const m = /^device-cmyk\(\s*([^()/]+?)\s*\)$/i.exec(v.trim()), said = m?.[1].split(/\s*,\s*|\s+/);
  if (said?.length !== 4) return null;
  const n = said.map((s) => (/^\d*\.?\d+%?$/.test(s) ? parseFloat(s) / (s.endsWith('%') ? 100 : 1) : NaN));
  return n.every((x) => x >= 0 && x <= 1) ? (n as InkMix) : null;
}
export const inkValue = (m: InkMix) => `device-cmyk(${m.map((x) => +x.toFixed(4)).join(' ')})`;
/** A color this can be said of: one that is not gray, for a gray is of the black ink. */
export const inkable = (hex: string) => /^[0-9a-f]{6}$/.test(hex) && !(hex.slice(0, 2) === hex.slice(2, 4) && hex.slice(2, 4) === hex.slice(4));

/** A declaration of `:root` that says the inks of a color, as it should. */
export const isInk = (property: string, value: string) => { const hex = NAME.exec(property)?.[1]; return !!hex && inkable(hex) && !!inkMix(value); };

const root = (prelude: string) => prelude.trim().toLowerCase() === ':root';
/** What the stylesheet says, by the color as six digits. */
export function inksOf(css: readonly string[]): Map<string, InkMix> {
  const out = new Map<string, InkMix>();
  for (const text of css) for (const r of topRules(text)) if (root(r.prelude)) for (const d of parseDeclarations(uncommented(r.body))) {
    const hex = NAME.exec(d.property)?.[1], mix = hex && inkable(hex) ? inkMix(d.value) : null;
    if (mix) out.set(hex!, mix);
  }
  return out;
}
