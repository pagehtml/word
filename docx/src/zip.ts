// The .docx file as a zip, read and written with fflate.
import { FileError } from '../../document/src/parse';
import { say } from '../../document/src/words';
import { strToU8, unzipSync, zipSync } from 'fflate';

const NOTHING = new Uint8Array();
/** What a file may come to unpacked, and one part of its text: past every book, and short of what a computer has. */
const LARGEST = 1.5 * 2 ** 30, LONGEST = 2 ** 27;
export class TooLarge extends FileError {}
/** By what the file says each part comes to, before any is unpacked: no more than that is ever made of it. */
function fits(file: Uint8Array): Record<string, Uint8Array> {
  let total = 0;
  return unzipSync(file, { filter: (f) => {
    if ((total += f.originalSize) > LARGEST || (f.originalSize > LONGEST && /\.(?:xml|rels)$/i.test(f.name))) throw new TooLarge(say('open.docx-too-big'));
    return true;
  } });
}

export class Zip {
  /** The text of a part, once it was read or written: a part is asked for many times, and some are millions of letters. */
  private texts = new Map<string, string>();
  /** Parts written as text whose bytes are not made yet. */
  private unwritten = new Set<string>();
  private constructor(private files: Record<string, Uint8Array>) {}
  static open(file: ArrayBuffer): Zip { return new Zip(fits(new Uint8Array(file))); }
  static empty(): Zip { return new Zip({}); }
  get names(): string[] { return Object.keys(this.files); }
  text(name: string): string | undefined {
    const known = this.texts.get(name), b = this.files[name];
    if (known !== undefined || !b) return known;
    const text = new TextDecoder('utf-8', { ignoreBOM: true }).decode(b);
    this.texts.set(name, text);
    return text;
  }
  bin(name: string): Uint8Array | undefined { return this.unwritten.has(name) ? this.written()[name] : this.files[name]; }
  set(name: string, text: string): this { this.texts.set(name, text); this.unwritten.add(name); this.files[name] ??= NOTHING; return this; }
  put(name: string, bytes: Uint8Array): this { this.texts.delete(name); this.unwritten.delete(name); this.files[name] = bytes; return this; }
  private written(): Record<string, Uint8Array> {
    for (const name of this.unwritten) this.files[name] = strToU8(this.texts.get(name)!);
    this.unwritten.clear();
    return this.files;
  }
  /** Compressed, for a file that is kept. */
  packed(): Uint8Array { return zipSync(this.written(), { level: 6, mtime: new Date(1980, 0, 1) }); }
  /** Stored, not compressed: the converter's own copy is read back at once. One date for all: the same content, the same bytes. */
  bytes(): ArrayBuffer { const b = zipSync(this.written(), { level: 0, mtime: new Date(1980, 0, 1) }); return b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) as ArrayBuffer; }
}
