// Which way a language runs. Apart from words.ts, whose texts are of the interface and are not to go into what is public.
const RIGHT_TO_LEFT = ['he', 'ar', 'fa'];
/** The direction of the window in a language. A document has its own. */
export const directionIn = (lang: string): 'rtl' | 'ltr' => (RIGHT_TO_LEFT.includes(lang.split('-')[0]) ? 'rtl' : 'ltr');
