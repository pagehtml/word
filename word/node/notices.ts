import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

/** The licences of the packages in the file, from the packages themselves. */
export function noticesOf(inputs: string[]): string {
  const roots = new Set(inputs.filter((f) => f.includes('node_modules')).map((f) => /^(.*node_modules\/(?:@[^/]+\/[^/]+|[^/]+))\//.exec(f)![1]));
  return [...roots].map((r) => {
    const p = JSON.parse(readFileSync(join(r, 'package.json'), 'utf8')) as { name: string; version: string; license: string }, file = readdirSync(r).find((x) => /^licen[cs]e/i.test(x));
    if (!file) throw new Error(`${p.name}: no licence to put in the package`);
    return `${p.name} ${p.version} (${p.license})\n\n${readFileSync(join(r, file), 'utf8').trim()}`;
  }).sort().join('\n\n---\n\n');
}
