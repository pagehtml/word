// pagehtml-word report.docx [report.page.html]: from Word to PageHTML; and the other way when the file is PageHTML.
import { readFileSync, writeFileSync } from 'node:fs';
import { basename } from 'node:path';
import { parseArgs } from 'node:util';
import { fromWord, toWord, type Font, type Notice } from './node';

const HELP = `pagehtml-word report.docx [report.page.html]   from Word to PageHTML
pagehtml-word report.page.html [report.docx]   from PageHTML to Word

What is in the file says which way, and not its name. With no second name, what is made stands beside the file, under its name.

  --title "A title"          in place of the one that the file says
  --language he              in place of the one that its letters say (to PageHTML)
  --font Body=body.woff2     puts a font in the file (to PageHTML). Say it again for more. For bold and italic:
                             Body:700=body-bold.woff2, Body:italic=…, Body:700italic=…
  --quiet                    does not say what did not go over`;

function fontOf(said: string): Font {
  const m = /^([^=]+?)(?::(\d{3})?(italic)?)?=(.+)$/.exec(said);
  if (!m) throw new Error(`--font ${said}: write it as Name=file.woff2`);
  return { family: m[1], data: new Uint8Array(readFileSync(m[4])), ...(m[2] ? { weight: Number(m[2]) } : {}), ...(m[3] ? { italic: true } : {}) };
}
function read() {
  try {
    const { values: v, positionals: at } = parseArgs({ allowPositionals: true, options: { help: { type: 'boolean', short: 'h' }, title: { type: 'string' }, language: { type: 'string' }, font: { type: 'string', multiple: true }, quiet: { type: 'boolean' } } });
    if (v.help || !at.length || at.length > 2) return { help: true, asked: !!v.help };
    return { from: at[0], to: at[1], v, fonts: (v.font ?? []).map(fontOf) };
  } catch (e) { return { wrong: (e as Error).message }; }
}
const tell = (all: Notice[]) => { for (const n of all) if (n.level !== 'ok') console.error(`${n.level}: ${n.text}`); };

const said = read();
if (said.help) { console.log(HELP); process.exitCode = said.asked ? 0 : 2; }
else if (said.wrong !== undefined) { console.error(said.wrong); process.exitCode = 2; }
else {
  const { from, v, fonts } = said as Required<typeof said>;
  try {
    const file = new Uint8Array(readFileSync(from)), word = file[0] === 0x50 && file[1] === 0x4b || file[0] === 0xd0 && file[1] === 0xcf, stem = from.replace(/(?:\.page)?\.(?:html?|docx)$/i, ''), to = said.to ?? `${stem}${word ? '.page.html' : '.docx'}`;
    if (to === from) throw new Error('what is made would stand in place of the file: give it another name');
    if (word) {
      const made = await fromWord(file, { title: v.title, language: v.language, fonts });
      if (made.title === 'Document' && !v.title) made.html = made.html.replace('<title>Document</title>', () => `<title>${basename(stem).replace(/&/g, '&amp;').replace(/</g, '&lt;')}</title>`);
      writeFileSync(to, made.html); console.log(`${to}: PageHTML${made.sealed ? ', with its fonts' : ', with no fonts in it'}`); if (!v.quiet) tell(made.notices);
    } else {
      if (fonts.length || v.language) throw new Error('--font and --language are for the way to PageHTML');
      const made = await toWord(file, { title: v.title });
      writeFileSync(to, made.bytes); console.log(`${to}: Word`); if (!v.quiet) tell(made.notices);
    }
  } catch (e) { console.error(`${from}: ${(e as Error).message}`); process.exitCode = 1; }
}
