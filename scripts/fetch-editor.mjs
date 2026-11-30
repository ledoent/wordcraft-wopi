#!/usr/bin/env node
// Download the pinned WordCraft web editor (editor.lock.json), check its sha256, unpack it into
// editor/ and precompress the big files (gzip and brotli) for @fastify/static's preCompressed.
//   node scripts/fetch-editor.mjs [--cache <dir>]
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { dirname, join, normalize, resolve } from 'node:path';
import { brotliCompressSync, constants, gzipSync } from 'node:zlib';
import JSZip from 'jszip';

const root = resolve(import.meta.dirname, '..');
const lock = JSON.parse(readFileSync(join(root, 'editor.lock.json'), 'utf8'));
const cacheArg = process.argv.indexOf('--cache');
const cache = resolve(cacheArg > 0 ? process.argv[cacheArg + 1] : join(root, '.cache'));
const out = join(root, 'editor');
mkdirSync(cache, { recursive: true });
const zipPath = join(cache, `${lock.name}-${lock.version}.zip`);

const sha256 = (buf) => createHash('sha256').update(buf).digest('hex');
let zip = existsSync(zipPath) ? readFileSync(zipPath) : null;
if (!zip || sha256(zip) !== lock.sha256) {
  console.log(`fetch-editor: downloading ${lock.url}`);
  const res = await fetch(lock.url);
  if (!res.ok) throw new Error(`download failed: HTTP ${res.status}`);
  zip = Buffer.from(await res.arrayBuffer());
  writeFileSync(zipPath, zip);
}
const got = sha256(zip);
if (got !== lock.sha256) throw new Error(`checksum mismatch: expected ${lock.sha256}, got ${got}`);

rmSync(out, { recursive: true, force: true });
const archive = await JSZip.loadAsync(zip);
const prefix = `${lock.folder}/`;
let files = 0;
for (const entry of Object.values(archive.files)) {
  if (entry.dir || !entry.name.startsWith(prefix)) continue;
  const rel = normalize(entry.name.slice(prefix.length));
  if (rel.startsWith('..') || rel.startsWith('/')) throw new Error(`unsafe path in archive: ${entry.name}`);
  const target = join(out, rel);
  mkdirSync(dirname(target), { recursive: true });
  const bytes = await entry.async('nodebuffer');
  writeFileSync(target, bytes);
  files++;
  if (/\.(wasm|js|html|css|svg|json)$/.test(rel) && bytes.length > 1024) {
    writeFileSync(`${target}.gz`, gzipSync(bytes, { level: 9 }));
    writeFileSync(`${target}.br`, brotliCompressSync(bytes, { params: { [constants.BROTLI_PARAM_QUALITY]: 9, [constants.BROTLI_PARAM_SIZE_HINT]: bytes.length } }));
  }
}
console.log(`fetch-editor: ${lock.name} ${lock.version}: ${files} files in ${out}`);
