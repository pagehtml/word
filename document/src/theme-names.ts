// The names of a theme that whoever picks one sees. Apart from theme.ts, which the public checker reads too: the texts of
// the interface are not to go into it.
import { say } from './words';

/** The names of a theme that Word has too, in its order: its own name for each, and for whoever picks one. */
export const THEME_COLORS: { name: string; word: string; uses: string; title: string; hex: string }[] = [
  { name: '--pagehtml-theme-dark-1', word: 'dk1', uses: 'text1', get title() { return say('theme-color.text-1'); }, hex: '#000000' },
  { name: '--pagehtml-theme-light-1', word: 'lt1', uses: 'background1', get title() { return say('theme-color.background-1'); }, hex: '#ffffff' },
  { name: '--pagehtml-theme-dark-2', word: 'dk2', uses: 'text2', get title() { return say('theme-color.text-2'); }, hex: '#44546a' },
  { name: '--pagehtml-theme-light-2', word: 'lt2', uses: 'background2', get title() { return say('theme-color.background-2'); }, hex: '#e7e6e6' },
  ...['#4472c4', '#ed7d31', '#a5a5a5', '#ffc000', '#5b9bd5', '#70ad47'].map((hex, i) => ({ name: `--pagehtml-theme-accent-${i + 1}`, word: `accent${i + 1}`, uses: `accent${i + 1}`, get title() { return say('theme-color.accent', { n: i + 1 }); }, hex })),
  { name: '--pagehtml-theme-link', word: 'hlink', uses: 'hyperlink', get title() { return say('theme-color.link'); }, hex: '#0563c1' },
  { name: '--pagehtml-theme-link-visited', word: 'folHlink', uses: 'followedHyperlink', get title() { return say('theme-color.link-visited'); }, hex: '#954f72' },
];
/** Of headings and of text; `-complex`: Hebrew and Arabic, which Word keeps apart. `-source`: the name of the font in Word. */
export const THEME_FONTS = ['--pagehtml-theme-heading-font', '--pagehtml-theme-body-font', '--pagehtml-theme-heading-font-complex', '--pagehtml-theme-body-font-complex'] as const;
