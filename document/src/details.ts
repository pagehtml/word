// What a file says of itself beside its text: its title, and what Word calls its properties. None of it is on a page.
import type { HtmlNode } from './html';

export interface FileDetails { title?: string; subject?: string; keywords?: string; description?: string; category?: string }

/** Each by the name of its `meta`: those HTML has, and ours where it has none. */
export const DETAIL_META = { description: 'description', keywords: 'keywords', subject: 'pagehtml-subject', category: 'pagehtml-category' } as const satisfies Omit<Record<keyof FileDetails, string>, 'title'>;
const KINDS = Object.entries(DETAIL_META) as [keyof typeof DETAIL_META, string][];

const text = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'), value = (s: string) => text(s).replace(/"/g, '&quot;');

/** The lines of the `head` that say them, without those that are empty. */
export const detailsHtml = (d: FileDetails): string => [
  ...(d.title?.trim() ? [`<title>${text(d.title)}</title>`] : []),
  ...KINDS.filter(([k]) => d[k]?.trim()).map(([k, name]) => `<meta name="${name}" content="${value(d[k]!)}">`),
].join('\n');

/** What the `head` of a tree says. The first of a name is the one. */
export function detailsIn(root: HtmlNode): FileDetails {
  const head = root.childNodes?.find((n) => n.tagName === 'html')?.childNodes?.find((n) => n.tagName === 'head'), out: FileDetails = {};
  for (const n of head?.childNodes ?? []) {
    const of = (name: string) => n.attrs?.find((a) => a.name === name)?.value;
    if (n.tagName === 'title') out.title ??= n.childNodes?.map((c) => c.value ?? '').join('').replace(/\s+/g, ' ').trim() || undefined;
    const kind = n.tagName === 'meta' && KINDS.find(([, name]) => name === of('name')?.trim().toLowerCase())?.[0];
    if (kind) out[kind] ??= of('content')?.trim() || undefined;
  }
  return Object.fromEntries(Object.entries(out).filter(([, v]) => v));
}
