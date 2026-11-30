#!/usr/bin/env node
// Start the built shim for the fast browser tests: a throwaway proof key and data dir.
import { execFileSync } from 'node:child_process';
import { existsSync, mkdirSync, rmSync } from 'node:fs';
import { join, resolve } from 'node:path';

const work = resolve(process.env.SHIM_WORK ?? 'test-results/shim');
rmSync(join(work, 'data'), { recursive: true, force: true });
mkdirSync(work, { recursive: true });
const key = join(work, 'proof-key.pem');
if (!existsSync(key)) execFileSync('openssl', ['genrsa', '-out', key, '2048'], { stdio: 'ignore' });
Object.assign(process.env, {
  PUBLIC_URL: process.env.PUBLIC_URL ?? 'http://localhost:9990',
  ALLOWED_WOPI_HOSTS: process.env.ALLOWED_WOPI_HOSTS ?? 'http://127.0.0.1:9800',
  RELAY_SECRET: process.env.RELAY_SECRET ?? 'relay-secret-test-only-0123456789',
  SESSION_KEY: process.env.SESSION_KEY ?? '0'.repeat(64),
  PROOF_KEY_FILE: key,
  DATA_DIR: join(work, 'data'),
  FORCE_WEBGL: '1',
  LOG_LEVEL: process.env.LOG_LEVEL ?? 'warn',
});
const { startShim } = await import(resolve('dist/server.js'));
const shim = await startShim();
console.log('shim ready');
process.once('SIGTERM', async () => {
  await shim.close();
  process.exit(0);
});
