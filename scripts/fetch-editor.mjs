#!/usr/bin/env node
// Download the pinned web editors (editor.lock.json), check each one's sha256, unpack each into
// editor/<app>/ and precompress the big files (gzip and brotli) for @fastify/static's preCompressed.
//   node scripts/fetch-editor.mjs [--cache <dir>]
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { basename, dirname, join, normalize, resolve } from 'node:path';
import { brotliCompressSync, constants, gzipSync } from 'node:zlib';
import JSZip from 'jszip';

const root = resolve(import.meta.dirname, '..');
const lock = JSON.parse(readFileSync(join(root, 'editor.lock.json'), 'utf8'));
const cacheArg = process.argv.indexOf('--cache');
const cache = resolve(cacheArg > 0 ? process.argv[cacheArg + 1] : join(root, '.cache'));
const out = join(root, 'editor');
mkdirSync(cache, { recursive: true });
const sha256 = (buf) => createHash('sha256').update(buf).digest('hex');

rmSync(out, { recursive: true, force: true });
for (const [app, editor] of Object.entries(lock.editors)) {
  const zipPath = join(cache, basename(new URL(editor.url).pathname));
  let zip = existsSync(zipPath) ? readFileSync(zipPath) : null;
  if (!zip || sha256(zip) !== editor.sha256) {
    console.log(`fetch-editor: downloading ${editor.url}`);
    const res = await fetch(editor.url);
    if (!res.ok) throw new Error(`${app}: download failed: HTTP ${res.status}`);
    zip = Buffer.from(await res.arrayBuffer());
    writeFileSync(zipPath, zip);
  }
  const got = sha256(zip);
  if (got !== editor.sha256) throw new Error(`${app}: checksum mismatch: expected ${editor.sha256}, got ${got}`);

  const archive = await JSZip.loadAsync(zip);
  const prefix = `${editor.folder}/`;
  const target = join(out, app);
  let files = 0;
  for (const entry of Object.values(archive.files)) {
    if (entry.dir || !entry.name.startsWith(prefix)) continue;
    const rel = normalize(entry.name.slice(prefix.length));
    if (rel.startsWith('..') || rel.startsWith('/')) throw new Error(`${app}: unsafe path in archive: ${entry.name}`);
    const file = join(target, rel);
    mkdirSync(dirname(file), { recursive: true });
    const bytes = await entry.async('nodebuffer');
    writeFileSync(file, bytes);
    files++;
    if (/\.(wasm|js|html|css|svg|json)$/.test(rel) && bytes.length > 1024) {
      writeFileSync(`${file}.gz`, gzipSync(bytes, { level: 9 }));
      writeFileSync(`${file}.br`, brotliCompressSync(bytes, { params: { [constants.BROTLI_PARAM_QUALITY]: 9, [constants.BROTLI_PARAM_SIZE_HINT]: bytes.length } }));
    }
  }
  if (!existsSync(join(target, 'index.html'))) throw new Error(`${app}: no index.html in ${editor.folder}/`);
  console.log(`fetch-editor: ${app}: ${files} files in ${target}`);
}
