// What a run asks of its font, and its emphasis marks: w14:ligatures, w14:numForm,
// w14:numSpacing, w14:stylisticSets and w:em → font-variant-ligatures, font-variant-numeric,
// font-feature-settings and text-emphasis, and back. Word makes no ligature that is not asked
// for, so the sheet says `no-common-ligatures` of the whole file (BODY_JOINS), and a run what it has past that.
import type { EmphasisMark, LetterLook } from '../../document/src/letters';

/** As Word's file says them: `none` and `default` too, which put back what a style said. */
export interface RawType { ligatures?: string; numForm?: string; numSpacing?: string; /** Numbers, with a space between. */ sets?: string; em?: string }
export const BODY_JOINS = 'no-common-ligatures';

export function readType(rpr: string): RawType {
  if (!/<w14:|<w:em /.test(rpr)) return {};
  const val = (tag: string) => rpr.match(new RegExp(`<${tag} [^>]*?w(?:14)?:val="(\\w+)"`))?.[1], sets = rpr.match(/<w14:stylisticSets(?:\s*\/>|>[\s\S]*?<\/w14:stylisticSets>)/)?.[0];
  const out: RawType = { ligatures: val('w14:ligatures'), numForm: val('w14:numForm'), numSpacing: val('w14:numSpacing'), em: val('w:em') };
  if (sets) out.sets = [...sets.matchAll(/<w14:styleSet\b[^>]*>/g)].filter((m) => !/w14:val="(?:0|false)"/.test(m[0])).map((m) => m[0].match(/w14:id="(\d+)"/)?.[1]).join(' ');
  return Object.fromEntries(Object.entries(out).filter(([, v]) => v !== undefined));
}

export interface TypeLook { joins?: string; figures?: string; sets?: string; marks?: string }
const MARK: Record<string, string> = { dot: 'dot', comma: 'sesame', circle: 'open circle', underDot: 'dot under' };
export function typeLook(p: RawType): TypeLook {
  const out: TypeLook = {}, l = p.ligatures ?? 'none', all = l === 'all';
  if (l !== 'none') {
    const more = [/iscretional/i.test(l) || all ? 'discretionary-ligatures' : '', /istorical/i.test(l) || all ? 'historical-ligatures' : ''].filter(Boolean);
    const joins = [...(/standard/.test(l) || all ? [] : [BODY_JOINS]), ...more].join(' ') || 'normal';
    if (joins !== BODY_JOINS) out.joins = joins;
  }
  const figures = [{ lining: 'lining-nums', oldStyle: 'oldstyle-nums' }[p.numForm ?? ''], { proportional: 'proportional-nums', tabular: 'tabular-nums' }[p.numSpacing ?? '']].filter(Boolean).join(' ');
  if (figures) out.figures = figures;
  const sets = (p.sets ?? '').split(' ').filter((n) => +n >= 1 && +n <= 20).map((n) => `"ss${n.padStart(2, '0')}"`).sort().join(', ');
  if (sets) out.sets = sets;
  if (MARK[p.em ?? '']) out.marks = MARK[p.em!];
  return out;
}
const KEYS = ['joins', 'figures', 'sets', 'marks'] as const;
/** What a character style says of these; what it does not is its paragraph's. */
export function typeSaid(p: RawType): TypeLook {
  const all = typeLook(p), said = { joins: p.ligatures, figures: p.numForm ?? p.numSpacing, sets: p.sets, marks: p.em };
  return Object.fromEntries(KEYS.filter((k) => said[k] !== undefined).map((k) => [k, all[k]]));
}

const CSS: Record<(typeof KEYS)[number], (v: string | undefined) => Record<string, string>> = {
  joins: (v) => ({ 'font-variant-ligatures': v ?? BODY_JOINS }),
  figures: (v) => ({ 'font-variant-numeric': v ?? 'normal' }),
  sets: (v) => ({ 'font-feature-settings': v ?? 'normal' }),
  marks: (v) => ({ 'text-emphasis-style': v?.replace(' under', '') ?? 'none', ...(v ? { 'text-emphasis-position': `${v.endsWith(' under') ? 'under' : 'over'} right` } : {}) }),
};
/** The declarations that make `was` this; with no `was`, those of what is said. */
export const typeCss = (l: TypeLook, was: TypeLook = {}): Record<string, string> => Object.assign({}, ...KEYS.filter((k) => l[k] !== was[k]).map((k) => CSS[k](l[k])));
/** Of a character style: what it names, even when that is nothing. */
export const typeCssSaid = (l: TypeLook): Record<string, string> => Object.assign({}, ...KEYS.filter((k) => k in l).map((k) => CSS[k](l[k])));

// The way back.

export const NO_TYPE = {
  em: '<w:em w:val="none"/>', ligatures: '<w14:ligatures w14:val="none"/>', numForm: '<w14:numForm w14:val="default"/>', numSpacing: '<w14:numSpacing w14:val="default"/>', stylisticSets: '<w14:stylisticSets/>',
};
const EM: Record<EmphasisMark, string> = { dot: 'dot', circle: 'circle', sesame: 'comma' };
export function typeProps(s: LetterLook): Record<string, string> {
  const j = s.joins ?? '', kinds = [j === 'none' || /no-common/.test(j) ? '' : 'standard', j === 'none' || /no-contextual/.test(j) || /no-common/.test(j) ? '' : 'contextual', /(^| )historical/.test(j) ? 'historical' : '', /(^| )discretionary/.test(j) ? 'discretional' : ''].filter(Boolean);
  const ligatures = !kinds.length ? 'none' : kinds.length === 4 ? 'all' : kinds.map((k, i) => (i ? k[0].toUpperCase() + k.slice(1) : k)).join(''), f = s.figures ?? '';
  const form = f.includes('lining') ? 'lining' : f.includes('oldstyle') ? 'oldStyle' : '', wide = f.includes('proportional') ? 'proportional' : f.includes('tabular') ? 'tabular' : '';
  return {
    em: s.marks ? `<w:em w:val="${s.marks === 'dot' && s.marksUnder ? 'underDot' : EM[s.marks]}"/>` : NO_TYPE.em,
    ligatures: `<w14:ligatures w14:val="${ligatures}"/>`,
    numForm: form ? `<w14:numForm w14:val="${form}"/>` : NO_TYPE.numForm, numSpacing: wide ? `<w14:numSpacing w14:val="${wide}"/>` : NO_TYPE.numSpacing,
    stylisticSets: s.sets ? `<w14:stylisticSets>${s.sets.split(', ').map((t) => `<w14:styleSet w14:id="${+t.slice(3, 5)}"/>`).join('')}</w14:stylisticSets>` : NO_TYPE.stylisticSets,
  };
}
