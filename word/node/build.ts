// Builds what is published of @pagehtml/word into dist/: the converter in one file, its types, and the notices of what is
// inside it. The renderer, by which the command makes a whole file, is installed with it; the converter itself asks for nothing.
import { build, type Plugin } from 'esbuild';
import { chmodSync, existsSync, mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { dirname, join } from 'node:path';
import { noticesOf } from './notices';
import { wordsOfFiles } from './words';

const HERE = join(import.meta.dirname, '..'), OUT = join(HERE, 'dist');
const own = JSON.parse(readFileSync(join(HERE, 'package.json'), 'utf8')) as Record<string, unknown>;

/** The command alone needs it. */
const NEEDS = { '@pagehtml/renderer': `^${(JSON.parse(readFileSync(createRequire(import.meta.url).resolve('@pagehtml/renderer/package.json'), 'utf8')) as { version: string }).version}` };

const words: Plugin = { name: 'words', setup(b) {
  // Where the texts are of more than files, those of this package stand in their place.
  const ours = join(HERE, 'src/words.ts');
  if (existsSync(ours)) b.onLoad({ filter: /[\\/]document[\\/]src[\\/]words\.ts$/ }, ({ path }) => ({ contents: readFileSync(ours, 'utf8').replace(/'[^'\n]*\/en\.json'/, "'./words/en.json'"), loader: 'ts', resolveDir: dirname(path) }));
  b.onLoad({ filter: /[\\/]words[\\/]en\.json$/ }, ({ path }) => ({ contents: JSON.stringify(wordsOfFiles(JSON.parse(readFileSync(path, 'utf8')) as Record<string, unknown>)), loader: 'json' }));
} };
/** mammoth opens a file with jszip. Here it opens it with fflate, which the package has already. */
const zip: Plugin = { name: 'zip', setup(b) {
  b.onLoad({ filter: /[\\/]mammoth[\\/]lib[\\/]zipfile\.js$/ }, ({ path }) => ({ contents: readFileSync(join(HERE, 'node/zipfile.cjs'), 'utf8'), loader: 'js', resolveDir: dirname(path) }));
} };

export async function buildWord(): Promise<{ dir: string; bytes: number }> {
  rmSync(OUT, { recursive: true, force: true }); mkdirSync(OUT);
  const made = await build({
    bundle: true, format: 'esm', target: 'es2022', legalComments: 'none', metafile: true, logLevel: 'warning', absWorkingDir: HERE, minifySyntax: true, splitting: true, chunkNames: 'convert-[hash]',
    entryPoints: { index: 'src/index.ts', node: 'src/node.ts', cli: 'src/cli.ts' }, outdir: 'dist', platform: 'browser', external: ['node:*', ...Object.keys(NEEDS)], plugins: [words, zip],
  });
  for (const f of Object.keys(made.metafile.outputs)) {
    const js = readFileSync(join(HERE, f), 'utf8').replace(/^ *\/\/ .*(?:node_modules|\/src\/|^ *\/\/ src\/).*\n/gm, '');
    writeFileSync(join(HERE, f), js);
  }
  writeFileSync(join(OUT, 'cli.js'), `#!/usr/bin/env node\n${readFileSync(join(OUT, 'cli.js'), 'utf8')}`); chmodSync(join(OUT, 'cli.js'), 0o755);
  writeFileSync(join(OUT, 'THIRD-PARTY-NOTICES.txt'), `mammoth was changed: it opens a file with fflate, and not with jszip.\n\n---\n\n${noticesOf(Object.keys(made.metafile.inputs).map((f) => join(HERE, f)))}\n`);
  writeFileSync(join(OUT, 'index.d.ts'), `${readFileSync(join(HERE, 'src/types.ts'), 'utf8').replace(/^\/\/ What this.*\n/, '')}
export declare const fromWord: Api['fromWord'];
export declare const toWord: Api['toWord'];
export declare const useBrotli: Api['useBrotli'];
/** Thrown when what was given is not a file that can be read. Its message is for whoever brought the file. */
export declare class NotReadError extends Error {}
`);
  for (const f of ['README.md', 'LICENSE', 'NOTICE']) writeFileSync(join(OUT, f), readFileSync(join(HERE, f)));
  const { name, description, version, license } = own;
  // What is published is this folder. The package of the source stays `private`, so it cannot go out by mistake.
  writeFileSync(join(OUT, 'package.json'), `${JSON.stringify({ name, version, description, license, author: 'Yechiel Ben David', type: 'module', main: 'node.js', types: 'index.d.ts', exports: { '.': { types: './index.d.ts', node: './node.js', default: './index.js' } }, bin: { 'pagehtml-word': 'cli.js' }, engines: { node: '>=20' }, dependencies: NEEDS, homepage: 'https://pagehtml.org', repository: { type: 'git', url: 'git+https://github.com/pagehtml/word.git' }, bugs: 'https://github.com/pagehtml/word/issues', keywords: ['pagehtml', 'docx', 'word', 'docx-to-html', 'html-to-docx', 'converter', 'footnotes', 'hebrew', 'arabic', 'rtl', 'ooxml'], publishConfig: { access: 'public' }, sideEffects: false }, null, 2)}\n`);
  return { dir: OUT, bytes: Object.values(made.metafile.outputs).reduce((n, o) => n + o.bytes, 0) };
}
if (process.argv[1] && dirname(process.argv[1]) === import.meta.dirname) { const r = await buildWord(); console.log(`${r.dir}: ${Math.round(r.bytes / 1024)} KB`); }
