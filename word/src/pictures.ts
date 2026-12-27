// The pictures of a Word file that a file of PageHTML may not have: a GIF becomes a PNG, and one that browsers do not show, such as
// EMF and WMF of Windows, an empty one that keeps its place and its words.
import { imageInfo } from '../../document/src/image';
import { fromBase64, toBase64 } from '../../document/src/write';
import { gifToPng, png } from './gif';

const EMPTY = `data:image/png;base64,${toBase64(png(1, 1, new Uint8Array(4)))}`, SHOWN = /^image\/(?:png|jpeg|svg\+xml)$/;

/** `unshown`: how many stay empty. `odd`: how many the converter counts as of another kind, those that were turned among them. */
export function withPictures(html: string): { html: string; unshown: number; odd: number } {
  const now = new Map<string, string | undefined>();
  let unshown = 0, odd = 0;
  const out = html.replace(/(<img\s(?:[^>"]|"[^"]*")*?\bsrc=")(data:[^"]*)"/g, (whole, before: string, url: string) => {
    if (!now.has(url)) now.set(url, instead(url));
    if (!/^data:image\/(?:png|jpe?g|svg\+xml)[;,]/.test(url)) odd++;
    const to = now.get(url);
    if (to === undefined) return whole;
    if (to === EMPTY) unshown++;
    return `${before}${to}"`;
  });
  return { html: out, unshown, odd };
}
/** What is put in its place. Undefined: it may stay. */
function instead(url: string): string | undefined {
  const { mime, width, height } = imageInfo(url);
  if (SHOWN.test(mime) && width && height) return undefined;
  const made = mime === 'image/gif' && url.includes(';base64,') ? gifToPng(fromBase64(url.slice(url.indexOf(',') + 1))) : undefined;
  return made ? `data:image/png;base64,${toBase64(made)}` : EMPTY;
}
