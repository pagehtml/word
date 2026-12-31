// What this package gives and takes. The build puts this file, as it is, at the head of index.d.ts, so it imports nothing.

/** Something to tell whoever brought the file. `lost`: it is not in what was made. `changed`: it is there in another way. `ok`: it went over. */
export interface Notice { level: 'lost' | 'changed' | 'ok'; text: string }

/** A font to put into the file. */
export interface Font {
  family: string;
  /** The bytes of a WOFF2, WOFF or TrueType file. */
  data: Uint8Array;
  weight?: number;
  italic?: boolean;
}
export interface FromOptions {
  /** Without it: the title that the Word file says, or its first heading. */
  title?: string;
  /** Such as "en" or "he". Without it: by the letters of the text. */
  language?: string;
  /** Fonts to put into the file. One whose family the text names is used for that text; the others, in this order, for what no named one has. */
  fonts?: Font[];
}
export interface FromWord {
  /** The PageHTML content. It is valid. `embed` of @pagehtml/renderer makes a file of it, which shows its own pages. */
  html: string;
  title: string;
  language: string;
  /** Every character has a font in the file, so its lines are the same everywhere. Fonts go in only when it is so. */
  sealed: boolean;
  /** Characters that no font at hand has. */
  missing: string[];
  notices: Notice[];
}
export interface ToOptions {
  /** Without it: the title of the PageHTML file. */
  title?: string;
}
export interface ToWord {
  /** The docx file. */
  bytes: Uint8Array;
  notices: Notice[];
}

export interface Api {
  /** A Word file (docx) as PageHTML. Runs nothing in it, and opens no connection. */
  fromWord(file: Uint8Array, options?: FromOptions): Promise<FromWord>;
  /** A PageHTML file as a Word file (docx). */
  toWord(file: Uint8Array | string, options?: ToOptions): Promise<ToWord>;
  /** How to open Brotli, which WOFF2 fonts are packed with. Node needs no call. In a browser, only when you give such fonts. */
  useBrotli(decode: (data: Uint8Array) => Uint8Array): void;
}
