# @pagehtml/word

Turns a Word file (docx) into [PageHTML](https://pagehtml.org), and PageHTML into a Word file, in Hebrew, Arabic, English and other languages. It needs no Word and no server, and works in Node and in a browser.

**This is version 0:** names may still change. To try it with a file of yours, with nothing to install: [pagehtml.org/try](https://pagehtml.org/try/).

## From the command line

```sh
npx @pagehtml/word report.docx                      # makes report.page.html
npx @pagehtml/word report.page.html copy.docx       # makes copy.docx
```

`report.page.html` is a PageHTML file: an ordinary HTML file with the [PageHTML viewer](https://www.npmjs.com/package/@pagehtml/renderer) embedded in it, which any browser opens in pages. With `--content` you get only the document, `report.html`, with no viewer in it.

The command says what did not go over. A file that is there already is written over only when you give its name. `--help` has the rest.

## From Word

In a program, `fromWord` gives the content: the document alone, in one HTML text.

```js example
import { readFileSync, writeFileSync } from 'node:fs';
import { fromWord } from '@pagehtml/word';

const { html, title, notices } = await fromWord(readFileSync('report.docx'));
writeFileSync('report.html', html);
console.log(title);
for (const n of notices) if (n.level !== 'ok') console.log(n.level, n.text);
```

- **The content is valid,** by [the checker](https://pagehtml.org/check/) of the standard.
- **What goes over:** styles, headings, lists and their numbers, tables, footnotes and endnotes, sections, columns, running heads, page numbers, pictures, drawings and text boxes, charts as drawings, equations, tracked changes and comments, fields to fill, tables of contents.
- **`notices` says what did not,** or went over in another way. Look at it before you send the file to others.
- **Nothing in the file is run.** Macros, and links that run code, do not go over.

### Fonts

A Word file names its fonts, and most often does not hold them. So the content names them too, and its lines may break elsewhere on another computer. The command puts Noto Serif into the file, which has the letters of Hebrew, Greek, Cyrillic and Latin. For another font, or for other letters, give it: `--font Body=body.woff2`, and again for each font. Together they need every letter of the text, or none of them goes in and the command says which letters they lack. Equations are drawn only with a font of mathematics, such as STIX Two Math, and the command says so when there is none. In a program:

```js example
import { readFileSync, writeFileSync } from 'node:fs';
import { fromWord } from '@pagehtml/word';

const { html, sealed, missing } = await fromWord(readFileSync('report.docx'), {
  fonts: [{ family: 'Body', data: readFileSync('body.woff2') }],
});
writeFileSync('report.html', html);
console.log(sealed, missing);
```

Fonts go in when together they have every character of the text. When they do not, none goes in, `sealed` is false, and `missing` has the characters. A font whose family the text names is used for that text, and the others for the rest. A font that says it may not be embedded is refused.

## To Word

```js example
import { readFileSync, writeFileSync } from 'node:fs';
import { toWord } from '@pagehtml/word';

const { bytes, notices } = await toWord(readFileSync('report.page.html'));
writeFileSync('report.docx', bytes);
for (const n of notices) console.log(n.text);
```

It is a Word file like any other: styles are Word's styles, footnotes are Word's footnotes, and tracked changes can be accepted there. The same file gives the same bytes.

## Show it, or make a PDF

What `fromWord` gives is the content alone. `embed(html)` of [@pagehtml/renderer](https://www.npmjs.com/package/@pagehtml/renderer) makes a PageHTML file of it, and any browser then shows its pages. [@pagehtml/pdf](https://www.npmjs.com/package/@pagehtml/pdf) makes a PDF. When no font is in it, both use Noto Serif, which has the letters of Hebrew, Greek, Cyrillic and Latin.

## What it does not do

- It reads `.docx`. An old `.doc`, or a file with a password, has to be saved again in Word.
- Word breaks lines and pages in a way of its own, so a page may end at another line than in Word.
- Pictures of the kinds EMF and WMF, of older Windows, are left as an empty place of the same size. In Word they can be saved as PNG.
- A GIF becomes a PNG of its first picture.
- An effect that the format does not have, such as a reflection of letters, is left out, and `notices` says so.

## Licence and credit

[Apache License 2.0](LICENSE). You may use it in any program, also one that is sold. Whoever passes it on gives with it the licence and the credit that is in [NOTICE](NOTICE). For a file that it made you owe nothing.

It is built on [mammoth](https://github.com/mwilliamson/mammoth.js) by Michael Williamson. The licences of what is inside it are in `THIRD-PARTY-NOTICES.txt`.
