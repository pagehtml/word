// Holds the built @pagehtml/word against Word files: what it makes of each is valid, goes back into Word, and comes out of there with
// the same words. Runs the examples of its README, and its command.
import { check } from '../check/index';
import { execFileSync } from 'node:child_process';
import { cpSync, existsSync, mkdtempSync, readdirSync, readFileSync, realpathSync, rmSync, symlinkSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import type { Api } from '../word/src/types';

type Pages = { embed(html: string): string; paginate(html: string): { missing: string[]; notDone: string[] } };

/** The words of a file, without the spaces between them. */
const wordsOf = (html: string) => html.slice(html.indexOf('<body')).replace(/<[^>]*>/g, '').replace(/&nbsp;|[\s\u200b-\u200f\u00ad]/g, '');
/** One Word file there and back. Empty: nothing is wrong. */
export async function trip(api: Api, file: Uint8Array): Promise<string[]> {
  const bad: string[] = [], one = await api.fromWord(file), wrong = check(one.html, { content: true }).findings.filter((f) => f.level === 'error');
  if (wrong.length) bad.push(`not valid: ${[...new Set(wrong.map((f) => f.rule))].join(', ')}`);
  if (/[\w] as [A-Z][\w ]*(?:"|%22|,)/.test(one.html.match(/font-family[:=][^;}>]*/g)?.join('\n') ?? '')) bad.push('a font by a name that nobody else knows');
  const back = await api.toWord(one.html), two = await api.fromWord(back.bytes), a = wordsOf(one.html), b = wordsOf(two.html);
  if (Buffer.compare(back.bytes, (await api.toWord(one.html)).bytes)) bad.push('the Word file is not the same twice');
  if (check(two.html, { content: true }).findings.some((f) => f.level === 'error')) bad.push('not valid after Word');
  // What stands on the page by itself, such as a text box, may come at another place in the file. Nothing may be lost.
  if (a !== b && [...a].sort().join('') !== [...b].sort().join('')) { let i = 0; while (a[i] === b[i]) i++; bad.push(`other words after Word, from letter ${i} of ${a.length}, and then ${b.length}`); }
  return bad;
}

/** `dir`: the built package. `files`: a folder of Word files. `font`: a WOFF2 with the letters of the first of them. `renderer`: the built @pagehtml/renderer, which the command needs. */
export async function runWord(dir: string, files: string, font: string, renderer: string): Promise<{ bad: string[]; ran: string }> {
  const bad: string[] = [], tmp = mkdtempSync(join(tmpdir(), 'pagehtml-word-')), at = join(tmp, 'node_modules/@pagehtml/word');
  cpSync(dir, at, { recursive: true }); symlinkSync(realpathSync(renderer), join(at, '../renderer'));
  const api = (await import(pathToFileURL(join(at, 'node.js')).href)) as Api, all = readdirSync(files).filter((f) => f.endsWith('.docx')).sort();
  for (const f of all) for (const b of await trip(api, new Uint8Array(readFileSync(join(files, f)))).catch((e: Error) => [e.message])) bad.push(`${f}: ${b}`);

  // The renderer's own font has every letter of a Word file in Hebrew: also in italic, and when a family is named twice.
  const { embed, paginate } = (await import(pathToFileURL(join(realpathSync(renderer), 'node.js')).href)) as Pages;
  for (const f of all) {
    const whole = embed((await api.fromWord(new Uint8Array(readFileSync(join(files, f))))).html), { missing, notDone } = paginate(whole), lost = missing.filter((c) => /[\u05d0-\u05ea]/.test(c));
    const faults = new Set(check(whole).findings.filter((x) => x.level === 'error' && (x.rule !== 'font-coverage' || !(missing.length || notDone.length))).map((x) => x.rule));
    // Equations need a font of mathematics, which the renderer has not: that is said, and not silent.
    if (/<math[\s>]/.test(whole) !== notDone.some((x) => x.startsWith('equations'))) faults.add('equations');
    if (lost.length || faults.size) bad.push(`${f} as a whole file: ${[...lost, ...faults].join(' ')}`);
  }

  // With a font: all of it or none, and a file that is sealed says so to the check as well.
  const plain = await api.toWord('<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><meta name="pagehtml" content="1"><title>Maps &amp; more</title></head><body><h1>On Old Maps</h1><p>A map is an argument.</p></body></html>'), given = { family: 'Body', data: new Uint8Array(readFileSync(font)) };
  const sealed = await api.fromWord(plain.bytes, { fonts: [given] }), wrong = check(sealed.html, { sealed: true, content: true }).findings.filter((f) => f.level === 'error');
  if (!sealed.sealed || sealed.missing.length || wrong.length || sealed.title !== 'Maps & more' || sealed.language !== 'en') bad.push(`with a font: ${JSON.stringify({ sealed: sealed.sealed, missing: sealed.missing, title: sealed.title, language: sealed.language, wrong: wrong.map((f) => f.rule) })}`);
  const other = await api.fromWord((await api.toWord('<!DOCTYPE html><html lang="ja"><head><meta charset="utf-8"><meta name="pagehtml" content="1"><title>x</title></head><body><p>地図</p></body></html>')).bytes, { fonts: [given] });
  if (other.sealed || !other.missing.includes('地') || other.html.includes('@font-face')) bad.push('a font without the letters of the text went in');
  // What is no Word file is refused in words.
  for (const [what, data] of [['an old .doc', Uint8Array.of(0xd0, 0xcf, 0x11, 0xe0)], ['a picture', Uint8Array.of(1, 2, 3)], ['a cut file', new Uint8Array(readFileSync(join(files, all[0]))).subarray(0, 900)]] as const)
    if (await api.fromWord(data).then(() => true, (e: Error) => e.name !== 'NotReadError' || !e.message)) bad.push(`${what} is not refused`);

  const examples = [...readFileSync(join(dir, 'README.md'), 'utf8').matchAll(/```js example\n([^]*?)```/g)].map((m) => m[1]);
  writeFileSync(join(tmp, 'report.docx'), plain.bytes); cpSync(font, join(tmp, 'body.woff2')); writeFileSync(join(tmp, 'report.page.html'), sealed.html);
  examples.forEach((code, i) => { const f = join(tmp, `${i}.mjs`); writeFileSync(f, code); try { execFileSync('node', [f], { cwd: tmp, encoding: 'utf8', stdio: 'pipe' }); } catch (e) { bad.push(`README, example ${i + 1}: ${(e as Error).message.slice(0, 300)}`); } });
  const cli = (...args: string[]) => execFileSync('node', [join(at, 'cli.js'), ...args], { cwd: tmp, encoding: 'utf8', stdio: 'pipe' });
  try {
    const has = (f: string) => readFileSync(join(tmp, f), 'utf8'), faults = (f: string, content: boolean) => check(has(f), { content }).findings.some((x) => x.level === 'error');
    const refused = (...args: string[]) => { try { cli(...args); return false; } catch (e) { return /is there already/.test((e as { stderr: string }).stderr); } };
    // A whole file, with a font of ours and with one that is given; and what is there already is not written over by itself.
    if (!refused('report.docx') || has('report.page.html') !== sealed.html) bad.push('the command writes over a file with no word of it');
    rmSync(join(tmp, 'report.page.html'));
    if (cli('report.docx') !== 'report.page.html: 1 page\n' || faults('report.page.html', false) || !has('report.page.html').includes('data-pagehtml-renderer')) bad.push('the command, from Word to a file');
    if (cli('report.docx', 'own.page.html', '--font', 'Body=body.woff2') !== 'own.page.html: 1 page\n' || faults('own.page.html', false)) bad.push('the command, with a font');
    rmSync(join(tmp, 'report.html'), { force: true });
    if (cli('report.docx', '--content', '--font', 'Body=body.woff2') !== 'report.html: PageHTML content, with its fonts\n' || faults('report.html', true) || has('report.html').includes('data-pagehtml-renderer')) bad.push('the command, from Word to content');
    if (!refused('report.page.html')) bad.push('the command writes over the Word file that it was made from');
    if (cli('report.page.html', 'again.docx') !== 'again.docx: Word\n' || !existsSync(join(tmp, 'again.docx'))) bad.push('the command, to Word');
  } catch (e) { bad.push(`the command: ${(e as Error).message.slice(0, 300)}`); }
  rmSync(tmp, { recursive: true, force: true });
  return { bad, ran: `${all.length} Word files there and back; ${examples.length} examples and the command` };
}
