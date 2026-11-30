#!/usr/bin/env node
// Build the server (tsc → dist/) and the host page bundle (esbuild → dist/host/).
import { execFileSync } from 'node:child_process';
import { copyFileSync, mkdirSync, rmSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { build } from 'esbuild';

const root = resolve(import.meta.dirname, '..');
rmSync(join(root, 'dist'), { recursive: true, force: true });
execFileSync(process.execPath, [join(root, 'node_modules/typescript/bin/tsc'), '-p', join(root, 'tsconfig.build.json')], { stdio: 'inherit' });
mkdirSync(join(root, 'dist/host'), { recursive: true });
await build({
  entryPoints: [join(root, 'host/host.ts')],
  outfile: join(root, 'dist/host/host.js'),
  bundle: true,
  format: 'esm',
  target: 'es2022',
  minify: true,
  sourcemap: true,
  legalComments: 'linked',
});
copyFileSync(join(root, 'host/host.css'), join(root, 'dist/host/host.css'));
console.log('build: dist/ and dist/host/ ready');
