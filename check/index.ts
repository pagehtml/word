// The checker of PageHTML as a library: a file goes in, and what is not as the standard says comes out.
// It touches no file, no network and no browser.
import { EDITION, inspect, type Finding } from '../document/src/check';
import { fontReader } from './font';

export { EDITION, type Finding };

export interface Options {
  /** The name of the file, to hold that too. */
  name?: string;
  /** Hold it to what a file for others is: every character that is drawn is in a font of the file. */
  sealed?: boolean;
  /** It is content, with no renderer in it yet. Without this, it is held to be a whole PageHTML file. */
  content?: boolean;
}
export interface Report {
  /** No rule is broken. Advice does not count. */
  valid: boolean;
  findings: Finding[];
  /** The rules of the core for a writer that no program can hold this file against, or that were not asked for. */
  untested: string[];
  /** Fonts that could not be read, so their rules were not checked. */
  unread: { family: string; why: string }[];
}

/** Check a file: its bytes, or its text. */
export function check(file: Uint8Array | string, { content, ...o }: Options = {}): Report {
  const unread: Report['unread'] = [];
  const html = typeof file === 'string' ? file : new TextDecoder('utf-8').decode(file);
  const font = fontReader((family, why) => { if (!unread.some((u) => u.family === family && u.why === why)) unread.push({ family, why }); });
  const { findings, untested } = inspect(html, { font, ...o, whole: !content });
  return { valid: !findings.some((f) => f.level === 'error'), findings, untested, unread };
}
