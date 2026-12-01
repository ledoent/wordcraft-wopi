import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

export interface Config {
  /** Where browsers reach the public listener (richdocuments' `public_wopi_url`), no trailing slash. */
  publicUrl: string;
  /** Origins of the WOPI hosts (Nextcloud) the shim may call; anything else is refused. */
  allowedWopiHosts: string[];
  /** Origins that may frame the editor page (Nextcloud's browser origins). */
  frameAncestors: string[];
  /** Shared secret for relay join tokens (16+ characters). */
  relaySecret: string;
  /** 32-byte key that encrypts access tokens at rest. */
  sessionKey: Buffer;
  /** PEM private keys for WOPI proofs: the current one, and the previous during a rotation. */
  proofKey: string;
  proofKeyOld: string | null;
  /** Where rooms, sessions and failed saves live. Holds whole documents. */
  dataDir: string;
  /** The editors' static files, one folder per app (docs, sheets, slides): pnpm fetch-editor. */
  editorDir: string;
  /** The host page bundle (host/ built by scripts/build.mjs). */
  hostDir: string;
  internalPort: number;
  publicPort: number;
  host: string;
  /** Relay autosave timing: after this much quiet, and at most this long after the first edit. */
  saveIdleMs: number;
  saveMaxMs: number;
  /** Rooms that are empty, fully saved and idle this long are removed from disk. */
  roomGcMs: number;
  /** Tell the editor to use WebGL2 instead of WebGPU (headless test browsers). */
  forceWebgl: boolean;
}

function required(env: NodeJS.ProcessEnv, name: string): string {
  const value = env[name];
  if (!value) throw new Error(`Set ${name}`);
  return value;
}

function origins(value: string, name: string): string[] {
  return value
    .split(/[\s,]+/)
    .filter(Boolean)
    .map((raw) => {
      const url = new URL(raw);
      if (url.pathname !== '/' || url.search || url.hash) throw new Error(`${name}: ${raw} must be an origin (scheme://host[:port])`);
      return url.origin;
    });
}

export function loadConfig(env: NodeJS.ProcessEnv = process.env): Config {
  const publicUrl = new URL(required(env, 'PUBLIC_URL')).href.replace(/\/$/, '');
  const relaySecret = required(env, 'RELAY_SECRET');
  if (relaySecret.length < 16) throw new Error('RELAY_SECRET must be at least 16 characters');
  const sessionKey = Buffer.from(required(env, 'SESSION_KEY'), 'hex');
  if (sessionKey.length !== 32) throw new Error('SESSION_KEY must be 64 hex characters (32 bytes)');
  const allowedWopiHosts = origins(required(env, 'ALLOWED_WOPI_HOSTS'), 'ALLOWED_WOPI_HOSTS');
  const frameAncestors = origins(env.FRAME_ANCESTORS ?? env.ALLOWED_WOPI_HOSTS!, 'FRAME_ANCESTORS');
  const root = resolve(import.meta.dirname, '..');
  return {
    publicUrl,
    allowedWopiHosts,
    frameAncestors,
    relaySecret,
    sessionKey,
    proofKey: readFileSync(required(env, 'PROOF_KEY_FILE'), 'utf8'),
    proofKeyOld: env.PROOF_KEY_OLD_FILE ? readFileSync(env.PROOF_KEY_OLD_FILE, 'utf8') : null,
    dataDir: resolve(env.DATA_DIR ?? './data'),
    editorDir: resolve(env.EDITOR_DIR ?? `${root}/editor`),
    hostDir: resolve(env.HOST_DIR ?? `${root}/dist/host`),
    internalPort: Number(env.INTERNAL_PORT ?? 9980),
    publicPort: Number(env.PUBLIC_PORT ?? 9990),
    host: env.HOST ?? '0.0.0.0',
    saveIdleMs: Number(env.SAVE_IDLE_MS ?? 1000),
    saveMaxMs: Number(env.SAVE_MAX_MS ?? 3000),
    roomGcMs: Number(env.ROOM_GC_MS ?? 24 * 3600 * 1000),
    forceWebgl: env.FORCE_WEBGL === '1',
  };
}
