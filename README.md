# PageHTML and Word

Turns a Word file (docx) into [PageHTML](https://pagehtml.org), and PageHTML into a Word file, in Hebrew, Arabic, English and other languages. By Yechiel Ben David.

**To use it:** `npm install @pagehtml/word`, and [its guide](word/README.md). **To try it** with a file of yours, with nothing to install: [pagehtml.org/try](https://pagehtml.org/try/).

| Folder | What is in it |
|---|---|
| [word/](word/README.md) | The package `@pagehtml/word`: its few names, its command, and its build |
| `docx/` | The converter itself, both ways |
| `document/` | Reading and writing PageHTML. The same source as in [pagehtml/pagehtml](https://github.com/pagehtml/pagehtml/tree/main/js) |
| `fonts/` | Reading a font file: what it covers, and what it allows |
| `check/` | The checker of the standard, by which the tests know that a file is valid |
| `test/` | Word files that were written for the tests, and what runs them |

```sh
npm ci
npm test
```

This builds the package into `word/dist`, checks the types, and takes each Word file there and back.

## Where to start reading

`docx/src/convert.ts` makes HTML of a Word file. [mammoth](https://github.com/mwilliamson/mammoth.js) gives the headings, lists and notes, and all the rest is read here from the XML of the file: how text looks in `text.ts`, pages in `page.ts`, tables in `tables.ts`, drawings in `shapes.ts`. `docx/src/export.ts` writes a Word file.

## Comments

Open an issue. A small Word file that shows the fault helps more than a description. An issue can be read by everyone, so please take out what is private. The files here are made from another repository, so please suggest a change in an issue and not in a pull request.

## Licence and credit

[Apache License 2.0](LICENSE). You may use, change and sell it, also inside a closed program. Whoever passes it on, or a program made from it, gives with it a copy of the licence and the credit in [NOTICE](NOTICE), and says in the files that were changed that they were.
