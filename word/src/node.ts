// The same in Node, which has Brotli of its own.
import { brotliDecompressSync } from 'node:zlib';
import { useBrotli } from './index';

export * from './index';
useBrotli((data) => new Uint8Array(brotliDecompressSync(data)));
