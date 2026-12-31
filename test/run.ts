// npm test: the built package on Word files, in test/files, with the examples of its README and its command.
import { join } from 'node:path';
import { runWord } from './word';

const HERE = import.meta.dirname;
const { bad, ran } = await runWord(join(HERE, '../word/dist'), join(HERE, 'files'), join(HERE, '../node_modules/@fontsource/frank-ruhl-libre/files/frank-ruhl-libre-latin-400-normal.woff2'), join(HERE, '../node_modules/@pagehtml/renderer'));
console.log(`${ran}; ${bad.length} faults`);
if (bad.length) { console.error(bad.join('\n')); process.exitCode = 1; }
