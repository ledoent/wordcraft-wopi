// What the shim must remember across a restart: editor sessions (with their WOPI access tokens,
// encrypted with SESSION_KEY) and, per file, which room generation is current and what has
// actually reached Nextcloud. Plain JSON files in DATA_DIR/state, replaced atomically.

import { createCipheriv, createDecipheriv, randomBytes } from 'node:crypto';
import { mkdirSync, readFileSync, renameSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import type { App } from './mimetypes.js';

export type Role = 'edit' | 'view';
/** `collab`: through the relay. `standalone`: one person, read only, no relay. */
export type Mode = 'collab' | 'standalone';

export interface Session {
  sid: string;
  wopiSrc: string;
  fileKey: string;
  version: string;
  token: string;
  /** When the access token expires (epoch ms). */
  tokenTtl: number;
  role: Role;
  mode: Mode;
  /** The room generation this session joins; fixed for its life. */
  generation: number;
  /** The relay user id: the Nextcloud user, or one per session for guests. */
  sub: string;
  name: string;
  lang: string;
  baseFileName: string;
  ext: string;
  /** The editor this session runs. */
  app: App;
  postMessageOrigin: string;
  closeButton: boolean;
  /** The page offers Nextcloud's sharing sidebar (richdocuments' UI_Share). */
  share?: boolean;
  /** The page offers Nextcloud's versions sidebar (UI_FileVersions). */
  versions?: boolean;
  createdAt: number;
  lastSeen: number;
  /** Its page has asked for a relay token to join the room. From then on, the person counts as in
   * the file only while the relay lists them or their page is open. */
  joined?: boolean;
}

export interface FileState {
  fileKey: string;
  /** The editor (and so the relay's app) the file's rooms are in. */
  app: App;
  /** A WOPISrc for the file, for saves retried without a page. */
  wopiSrc: string;
  generation: number;
  /** The highest relay revision that reached Nextcloud in this generation. */
  persistedRev: number;
  /** The file's LastModifiedTime that the room's content is based on (the last save, or the open). */
  baseMtime: string | null;
  /** A save was refused because the file changed elsewhere; cleared by Overwrite or Reload. */
  conflict: boolean;
  /** A version restore is under way; saves wait. */
  restoring: boolean;
  lastActivity: number;
}

interface StoredSession extends Omit<Session, 'token'> {
  tokenEnc: string;
}

export class State {
  readonly sessions = new Map<string, Session>();
  readonly files = new Map<string, FileState>();
  private readonly dir: string;
  private timer: NodeJS.Timeout | null = null;
  private readonly locks = new Map<string, Promise<unknown>>();

  constructor(
    dataDir: string,
    private readonly key: Buffer,
  ) {
    this.dir = join(dataDir, 'state');
    mkdirSync(this.dir, { recursive: true, mode: 0o700 });
    this.load();
  }

  private load(): void {
    const read = <T>(name: string): T[] => {
      try {
        return JSON.parse(readFileSync(join(this.dir, name), 'utf8')) as T[];
      } catch {
        return [];
      }
    };
    for (const s of read<StoredSession>('sessions.json')) {
      try {
        const { tokenEnc, ...rest } = s;
        // State written before Sheets and Slides has no `app`: it was all Docs.
        this.sessions.set(s.sid, { ...rest, app: rest.app ?? 'docs', token: this.decrypt(tokenEnc) });
      } catch {
        // Encrypted with another key: that session is gone; its page reattaches.
      }
    }
    for (const f of read<FileState>('files.json')) this.files.set(f.fileKey, { ...f, app: f.app ?? 'docs' });
  }

  private encrypt(text: string): string {
    const iv = randomBytes(12);
    const cipher = createCipheriv('aes-256-gcm', this.key, iv);
    const ct = Buffer.concat([cipher.update(text, 'utf8'), cipher.final()]);
    return Buffer.concat([iv, cipher.getAuthTag(), ct]).toString('base64');
  }

  private decrypt(blob: string): string {
    const raw = Buffer.from(blob, 'base64');
    const decipher = createDecipheriv('aes-256-gcm', this.key, raw.subarray(0, 12));
    decipher.setAuthTag(raw.subarray(12, 28));
    return Buffer.concat([decipher.update(raw.subarray(28)), decipher.final()]).toString('utf8');
  }

  /** Write soon (coalescing bursts). */
  changed(): void {
    if (this.timer) return;
    this.timer = setTimeout(() => this.flush(), 200);
    this.timer.unref?.();
  }

  flush(): void {
    if (this.timer) clearTimeout(this.timer);
    this.timer = null;
    const write = (name: string, value: unknown) => {
      const tmp = join(this.dir, `${name}.tmp`);
      writeFileSync(tmp, JSON.stringify(value), { mode: 0o600 });
      renameSync(tmp, join(this.dir, name));
    };
    write(
      'sessions.json',
      [...this.sessions.values()].map(({ token, ...rest }) => ({ ...rest, tokenEnc: this.encrypt(token) })),
    );
    write('files.json', [...this.files.values()]);
  }

  file(fileKey: string, wopiSrc: string, app: App): FileState {
    let f = this.files.get(fileKey);
    if (!f) {
      f = { fileKey, app, wopiSrc, generation: 1, persistedRev: 0, baseMtime: null, conflict: false, restoring: false, lastActivity: Date.now() };
      this.files.set(fileKey, f);
      this.changed();
    }
    return f;
  }

  /** Run `task` with file `fileKey` to itself: generation decisions and saves never interleave. */
  withFile<T>(fileKey: string, task: () => Promise<T>): Promise<T> {
    const prior = this.locks.get(fileKey) ?? Promise.resolve();
    const next = prior.then(task, task);
    const tail = next.catch(() => {});
    this.locks.set(fileKey, tail);
    void tail.then(() => {
      if (this.locks.get(fileKey) === tail) this.locks.delete(fileKey);
    });
    return next;
  }

  sessionsOf(fileKey: string): Session[] {
    return [...this.sessions.values()].filter((s) => s.fileKey === fileKey);
  }

  /** Forget sessions whose access token expired more than an hour ago. */
  expire(now = Date.now()): void {
    let any = false;
    for (const [sid, s] of this.sessions) {
      if (s.tokenTtl + 3600_000 < now) {
        this.sessions.delete(sid);
        any = true;
      }
    }
    if (any) this.changed();
  }
}
