// The shim's behaviour: opening a document (which room, which role), issuing relay join tokens,
// saving to Nextcloud, conflicts, version restores and clean-up. HTTP lives in server.ts.
//
// The rules (each has a test in tests/unit/office.test.ts):
// - Only the shim's record of what reached Nextcloud (`persistedRev`) counts as saved; the relay's
//   own `savedRev` is advisory (the editor reports Saved before the upload finishes; the host page
//   holds that message back until this module confirms the save).
// - Saves for one file run one at a time; an older revision never overwrites a newer one; a save
//   from a session of an old room generation is refused.
// - An empty room whose edits are all in Nextcloud is never reused: the next person starts a new
//   room from the file, which may hold more (a Ctrl+S whose last keystrokes never reached the
//   room, or a change made elsewhere). With unsaved edits in the room it is kept, and if the file
//   changed elsewhere the next save conflicts and people choose. "Empty" means nobody in it and
//   nobody on the way in: a page still loading, or open while it reconnects. A page that joined
//   and closed has left, however recently it opened.
// - A file that would start a new room must be the format its name says, undamaged: the editors
//   open a damaged package as an empty document, which autosave would write over the real file.

import { createHash, randomBytes } from 'node:crypto';
import { mkdirSync, readdirSync, readFileSync, renameSync, rmSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { issueToken } from 'craft-collab-embed/relay/token.mjs';
import type { Relay } from 'craft-collab-embed/relay/server.mjs';
import type { EventHub } from './events.js';
import { EDITABLE_EXTENSIONS, damage, extensionOf, sniffFormat, unsupportedMessage, type App, type Format } from './mimetypes.js';
import type { FileState, Role, Session, State } from './state.js';
import { WopiError, type FileInfo, type WopiClient, type WopiSource } from './wopi-client.js';

export type RelayLike = Pick<Relay, 'inspect' | 'dropRoom' | 'closeAll' | 'kick'>;
export type WopiLike = Pick<WopiClient, 'parse' | 'checkFileInfo' | 'getFile' | 'getTemplate' | 'putFile' | 'putRelativeFile'>;

/** Why a document can't be opened here, said to the person in richdocuments' error box. */
export class OpenRefused extends Error {}

const damagedMessage = (why: string) =>
  `This file looks damaged (${why}), so it isn't opened for editing: saving would replace it with an empty document. Download it to repair it.`;

export interface OpenRequest {
  wopiSrc: string;
  accessToken: string;
  /** access_token_ttl from the form: absolute expiry, epoch ms (0 or missing: unknown). */
  accessTokenTtl: number;
  lang: string;
  readonly: boolean;
  closeButton: boolean;
  /** richdocuments' `revisionhistory=1`: Nextcloud can show this person the file's versions. */
  revisionHistory?: boolean;
}

export interface OpenResult {
  session: Session;
  info: FileInfo;
}

export type SaveReason = 'autosave' | 'user' | 'close' | 'restore';

export interface SaveRequest {
  bytes: Uint8Array;
  name: string;
  saveAs: boolean;
  /** The relay revision the bytes hold (the editor's, when it said). */
  rev: number;
  reason: SaveReason;
  /** Overwrite a file that changed elsewhere (the person chose to). */
  force: boolean;
}

export type SaveResult =
  | { status: 'saved'; rev: number }
  | { status: 'skipped'; rev: number }
  | { status: 'saved-as'; name: string }
  | { status: 'download' }
  | { status: 'conflict' }
  | { status: 'reload' }
  | { status: 'retrying'; message: string }
  | { status: 'refused'; message: string };

/** An access token's expiry as epoch ms. richdocuments sends epoch ms (token_ttl × 1000); epoch
 * seconds and plain durations are accepted too rather than read as a date in 1970. */
export function tokenExpiry(ttl: number, now: number): number {
  if (!Number.isFinite(ttl) || ttl <= 0) return now + DEFAULT_TOKEN_TTL_MS;
  if (ttl > 1e12) return ttl;
  if (ttl > 1e9) return ttl * 1000;
  return now + ttl;
}

/** A page that hasn't asked to join its room yet may still be loading for this long. */
const JOINING_MS = 90_000;
const DEFAULT_TOKEN_TTL_MS = 10 * 3600_000;
const RETRY_EVERY_MS = 10_000;
const RESTORE_WAIT_MS = 60_000;

export class Office {
  private retryTimer: NodeJS.Timeout | null = null;
  private readonly pendingDir: string;
  /** Files read while opening (to check them), kept for the page's first `contents` request. */
  private readonly preloaded = new Map<string, { bytes: Uint8Array; at: number }>();

  constructor(
    private readonly state: State,
    private readonly wopi: WopiLike,
    private readonly relay: RelayLike,
    private readonly events: EventHub,
    private readonly opts: {
      relaySecret: string;
      dataDir: string;
      roomGcMs: number;
      /** The editors that are installed: other formats are refused. */
      apps: ReadonlySet<App>;
      now?: () => number;
    },
  ) {
    this.pendingDir = join(opts.dataDir, 'pending');
    mkdirSync(this.pendingDir, { recursive: true, mode: 0o700 });
  }

  private now(): number {
    return this.opts.now?.() ?? Date.now();
  }

  /** The relay document id of a file's current room. */
  static roomId(file: Pick<FileState, 'fileKey' | 'generation'>): string {
    return `${file.fileKey}:g${file.generation}`;
  }

  // ---------------------------------------------------------------- opening

  async open(req: OpenRequest): Promise<OpenResult> {
    const src = this.wopi.parse(req.wopiSrc);
    let info = await this.wopi.checkFileInfo(src, req.accessToken);
    const ext = extensionOf(info.BaseFileName);
    const app = EDITABLE_EXTENSIONS[ext];
    if (!app || !this.opts.apps.has(app)) throw new OpenRefused(unsupportedMessage(ext, this.opts.apps));
    if (info.WatermarkText || info.DisableExport || info.DisablePrint || info.DisableCopy || info.HideExportOption) {
      // Secure view and hide-download shares: the editor has its own export and download paths
      // and couldn't keep the promise those settings make.
      throw new OpenRefused("This share doesn't allow downloads, and WordCraft can't enforce that. Ask the owner for a share that allows downloading.");
    }
    const isVersion = src.version !== '0';
    const role: Role = info.UserCanWrite && !req.readonly && !isVersion ? 'edit' : 'view';
    const tokenTtl = tokenExpiry(req.accessTokenTtl, this.now());

    // New files: richdocuments names the template a file was made from (TemplateSource, sent on
    // the first open only) so that coolwsd can convert it into the file's format. Nextcloud has
    // already written the template's bytes into the file (or, for a blank New file, richdocuments'
    // own blank in the right format), so a file already in its format stays as it is. The editors
    // can't convert: a file still holding another format's template (a .ott made into a .docx) is
    // refused. Only an empty file is filled, and only from a template already in its format.
    if (info.TemplateSource && role === 'edit') {
      const current = await this.wopi.getFile(src, req.accessToken);
      if (sniffFormat(current) !== ext) {
        const template = current.length === 0 ? await this.wopi.getTemplate(info.TemplateSource) : null;
        if (!template || sniffFormat(template) !== ext) throw new OpenRefused(`This file was made from a template in another format, which WordCraft can't convert to .${ext}. Start from a blank file, or from a .${ext} template.`);
        const put = await this.wopi.putFile(src, req.accessToken, template, { isModifiedByUser: false });
        if (put.status !== 200) throw new WopiError(put.status, `Couldn't create the document from its template (HTTP ${put.status})`);
        info = await this.wopi.checkFileInfo(src, req.accessToken);
      }
    }

    const session = await this.state.withFile(src.fileKey, async () => {
      const file = this.state.file(src.fileKey, src.url, app);
      file.wopiSrc = src.url;
      file.lastActivity = this.now();
      await this.waitForRestore(file);
      if (file.app !== app) await this.switchApp(file, app);
      const { mode, loadsFile } = isVersion ? { mode: 'standalone' as const, loadsFile: false } : await this.chooseRoom(file, info, role);
      // This session may load the file into a new room: check it first, and keep the bytes for
      // the page, which asks for them next.
      let bytes: Uint8Array | null = null;
      if (loadsFile) {
        bytes = await this.wopi.getFile(src, req.accessToken);
        const why = damage(bytes, ext as Format);
        if (why) throw new OpenRefused(damagedMessage(why));
      }
      const sid = randomBytes(24).toString('base64url');
      this.dropStalePreloads();
      if (bytes) this.preloaded.set(sid, { bytes, at: this.now() });
      const s: Session = {
        sid,
        wopiSrc: src.url,
        fileKey: src.fileKey,
        version: src.version,
        token: req.accessToken,
        tokenTtl,
        role,
        mode,
        generation: file.generation,
        // Guests get a new random UserId on every CheckFileInfo; one id per session keeps their
        // relay identity stable across reconnects.
        sub: info.IsAnonymousUser || !info.UserId ? `guest-${sid.slice(0, 12)}` : String(info.UserId),
        name: String(info.UserFriendlyName || 'Guest').slice(0, 200),
        lang: req.lang,
        baseFileName: info.BaseFileName,
        ext,
        app,
        postMessageOrigin: String(info.PostMessageOrigin || src.origin),
        closeButton: req.closeButton,
        // Nextcloud's sharing and versions sidebars: never for link guests or an old version.
        share: Boolean(info.EnableShare) && !isVersion && !info.IsAnonymousUser,
        versions: Boolean(req.revisionHistory) && !isVersion && !info.IsAnonymousUser,
        createdAt: this.now(),
        lastSeen: this.now(),
      };
      this.state.sessions.set(sid, s);
      this.state.changed();
      return s;
    });
    return { session, info };
  }

  /** Which room a new session uses, whether a viewer goes standalone, and whether the session may
   * be the one that loads the file into the room. Runs under the file lock. */
  private async chooseRoom(file: FileState, info: FileInfo, role: Role): Promise<{ mode: 'collab' | 'standalone'; loadsFile: boolean }> {
    const room = await this.relay.inspect(file.app, Office.roomId(file));
    const joining = this.state.sessionsOf(file.fileKey).filter((s) => s.generation === file.generation && s.mode === 'collab' && this.onTheWayIn(s));
    const occupied = (room?.people.length ?? 0) + joining.length > 0;
    const mtime = info.LastModifiedTime ?? null;
    const changedOutside = file.baseMtime !== null && mtime !== null && mtime !== file.baseMtime;

    if (role === 'view') {
      // Nobody editing: the file itself is the truth, and a viewer can't open a room anyway (only
      // an editor may load the document into one).
      return { mode: room?.hasSnapshot && (room.people.length > 0 || joining.length > 0) ? 'collab' : 'standalone', loadsFile: false };
    }

    if (!room || !room.hasSnapshot) {
      if (!occupied) {
        // This session will load the file into a new room: it is the room's starting point.
        file.baseMtime = mtime;
        file.persistedRev = 0;
        file.conflict = false;
        this.state.changed();
      }
      return { mode: 'collab', loadsFile: true };
    }
    if (!occupied && room.rev <= file.persistedRev) {
      // Nobody is in the room and Nextcloud has everything it holds, perhaps more. A save the person
      // made (Ctrl+S) carries keystrokes the editor hadn't sent to the relay yet; if their tab
      // closed straight after, the room never got them, and reusing it would show the shorter
      // document and autosave it over the file. Or the file changed elsewhere. Either way the
      // file is the truth: start afresh from it.
      await this.newGeneration(file, changedOutside ? 'changed-outside' : 'file-ahead');
      file.baseMtime = mtime;
      this.state.changed();
      // The new room is empty: this session loads the file into it.
      return { mode: 'collab', loadsFile: true };
    }
    // Otherwise the room holds edits Nextcloud doesn't have: keep them. If the file also changed
    // elsewhere, the first save conflicts and the people in the room decide.
    return { mode: 'collab', loadsFile: false };
  }

  /** Whether a session's person may be in its room though the relay doesn't list them: their page
   * is still loading (it hasn't asked to join yet), or it is open but out of the room this moment
   * (reconnecting). A page that joined and has since closed is gone, however recently it opened;
   * counting it would keep a room the file is ahead of. */
  private onTheWayIn(s: Session): boolean {
    return this.events.connected(s.sid) || (!s.joined && this.now() - s.createdAt < JOINING_MS);
  }

  /** The file now opens in another editor (renamed, say, from .docx to .xlsx): start over in that
   * editor's rooms, unless the old room still has people or unsaved edits. Under the file lock. */
  private async switchApp(file: FileState, app: App): Promise<void> {
    const room = await this.relay.inspect(file.app, Office.roomId(file));
    if (room && room.people.length > 0) throw new OpenRefused('This file is still open under its old name. Try again once everyone has closed it.');
    if (room && room.rev > file.persistedRev) {
      throw new OpenRefused("This file has edits from before it was renamed that aren't saved yet. Rename it back and open it once to save them, then rename it again.");
    }
    await this.newGeneration(file, 'type-changed');
    file.app = app;
    this.state.changed();
  }

  /** Drop the current room and move the file to a new one. Under the file lock. */
  private async newGeneration(file: FileState, reason: string): Promise<void> {
    const id = Office.roomId(file);
    this.relay.closeAll(file.app, id);
    const dropped = await this.relay.dropRoom(file.app, id);
    if (!dropped) console.warn(`office: room ${id} still had people when dropped (${reason}); moving on`);
    file.generation += 1;
    file.persistedRev = 0;
    file.baseMtime = null;
    file.conflict = false;
    this.removePending(file.fileKey);
    this.state.changed();
    for (const s of this.state.sessionsOf(file.fileKey)) {
      if (s.mode === 'collab' && s.generation < file.generation) this.events.send(s.sid, { type: 'reload', reason });
    }
  }

  private async waitForRestore(file: FileState): Promise<void> {
    const end = this.now() + RESTORE_WAIT_MS;
    while (file.restoring && this.now() < end) await new Promise((r) => setTimeout(r, 250));
  }

  /** Open again for a session's page (after a reload event): same token, fresh decision. */
  async reopen(sid: string): Promise<OpenResult> {
    const old = this.session(sid);
    const result = await this.open({
      wopiSrc: old.version === '0' ? old.wopiSrc : old.wopiSrc,
      accessToken: old.token,
      accessTokenTtl: old.tokenTtl,
      lang: old.lang,
      readonly: old.role === 'view',
      closeButton: old.closeButton,
      revisionHistory: old.versions,
    });
    this.state.sessions.delete(sid);
    this.state.changed();
    return result;
  }

  session(sid: string): Session {
    const s = this.state.sessions.get(sid);
    if (!s) throw new WopiError(404, 'No such session');
    s.lastSeen = this.now();
    return s;
  }

  // ---------------------------------------------------------------- reading

  async contents(sid: string): Promise<Uint8Array> {
    const s = this.session(sid);
    const kept = this.preloaded.get(sid);
    this.preloaded.delete(sid);
    this.dropStalePreloads();
    if (kept && this.now() - kept.at <= JOINING_MS) return kept.bytes;
    const bytes = await this.wopi.getFile(this.wopi.parse(s.wopiSrc), s.token);
    // This session was opened to load the file into a new room, but too long ago to trust the
    // bytes it was checked with: check the fresh ones the same way.
    const why = kept ? damage(bytes, s.ext as Format) : null;
    if (why) throw new WopiError(422, damagedMessage(why));
    return bytes;
  }

  /** Forget bytes kept for pages that never asked for them. */
  private dropStalePreloads(): void {
    for (const [sid, v] of this.preloaded) if (this.now() - v.at > JOINING_MS) this.preloaded.delete(sid);
  }

  /** A relay join token for the session's room. */
  joinToken(sid: string): { token: string } | { reload: true } {
    const s = this.session(sid);
    if (s.mode !== 'collab') throw new WopiError(400, 'This session is not co-editing');
    const file = this.state.files.get(s.fileKey);
    if (!file || file.generation !== s.generation) return { reload: true };
    const nowS = Math.floor(this.now() / 1000);
    const exp = Math.min(nowS + 12 * 3600, Math.floor(s.tokenTtl / 1000));
    if (exp <= nowS) throw new WopiError(401, 'The access token expired');
    if (!s.joined) {
      s.joined = true;
      this.state.changed();
    }
    return { token: issueToken(this.opts.relaySecret, { doc: Office.roomId({ fileKey: s.fileKey, generation: s.generation }), sub: s.sub, name: s.name, role: s.role, app: s.app, exp }, nowS) };
  }

  /** Nextcloud gave the page a fresh access token. */
  refreshToken(sid: string, token: string, ttl: number): void {
    const s = this.session(sid);
    if (!/^[A-Za-z0-9]{8,128}$/.test(token)) throw new WopiError(400, 'Not an access token');
    s.token = token;
    s.tokenTtl = tokenExpiry(ttl, this.now());
    this.state.changed();
  }

  // ---------------------------------------------------------------- saving

  async save(sid: string, req: SaveRequest): Promise<SaveResult> {
    const s = this.session(sid);
    if (s.role !== 'edit' || s.version !== '0' || s.mode !== 'collab') return { status: 'refused', message: 'This session may not save' };
    const ext = extensionOf(req.name);
    if (req.saveAs) {
      // Save As to a format that keeps everything: a new file beside this one.
      if (!Object.hasOwn(EDITABLE_EXTENSIONS, ext) || sniffFormat(req.bytes) !== ext) return { status: 'download' };
      const put = await this.wopi.putRelativeFile(this.wopi.parse(s.wopiSrc), s.token, req.bytes, req.name);
      if (put.status === 200 && put.name) return { status: 'saved-as', name: put.name };
      return { status: 'download' };
    }
    // An export (PDF, Markdown…) or a copy in another format never replaces the file.
    if (ext !== s.ext || sniffFormat(req.bytes) !== s.ext) return { status: 'download' };

    return this.state.withFile(s.fileKey, async () => {
      const file = this.state.files.get(s.fileKey);
      if (!file || file.generation !== s.generation) return { status: 'reload' } as const;
      if (file.restoring) return { status: 'retrying', message: 'A version is being restored' } as const;
      if (file.conflict && !req.force) return { status: 'conflict' } as const;
      if (!req.force && req.rev <= file.persistedRev && req.rev > 0) return { status: 'skipped', rev: file.persistedRev } as const;
      file.lastActivity = this.now();
      return this.put(file, s, req);
    });
  }

  /** PutFile with the session's token, else any live editor's. Under the file lock. */
  private async put(file: FileState, s: Session, req: Pick<SaveRequest, 'bytes' | 'rev' | 'reason' | 'force'>): Promise<SaveResult> {
    const candidates = [s, ...this.state.sessionsOf(file.fileKey).filter((o) => o !== s && o.role === 'edit' && o.version === '0' && o.generation === file.generation).sort((a, b) => b.lastSeen - a.lastSeen)].filter(
      (c) => c.tokenTtl > this.now(),
    );
    let lastFailure = 'no editor with a valid access token';
    for (const c of candidates) {
      const result = await this.wopi.putFile(this.wopi.parse(c.wopiSrc), c.token, req.bytes, {
        timestamp: req.force ? undefined : (file.baseMtime ?? undefined),
        isModifiedByUser: true,
        isAutosave: req.reason === 'autosave',
        isExitSave: req.reason === 'close',
      });
      if (result.status === 200) {
        file.persistedRev = Math.max(file.persistedRev, req.rev);
        if (result.lastModifiedTime) file.baseMtime = result.lastModifiedTime;
        const wasConflict = file.conflict;
        file.conflict = false;
        this.removePending(file.fileKey);
        this.state.changed();
        for (const o of this.state.sessionsOf(file.fileKey)) {
          if (o.generation !== file.generation) continue;
          this.events.send(o.sid, { type: 'saved', rev: file.persistedRev });
          if (wasConflict) this.events.send(o.sid, { type: 'conflict-resolved' });
        }
        return { status: 'saved', rev: file.persistedRev };
      }
      if (result.status === 409 && result.conflict) {
        file.conflict = true;
        this.state.changed();
        for (const o of this.state.sessionsOf(file.fileKey)) if (o.generation === file.generation) this.events.send(o.sid, { type: 'conflict' });
        return { status: 'conflict' };
      }
      if (result.status === 401 || result.status === 403) {
        // That token is spent (expired, revoked, or write access withdrawn): try another editor's.
        c.tokenTtl = Math.min(c.tokenTtl, this.now());
        this.events.send(c.sid, { type: 'token-expired' });
        lastFailure = `HTTP ${result.status}`;
        continue;
      }
      // 423 (locked) or a server error: keep the bytes and try again shortly.
      lastFailure = `HTTP ${result.status}`;
      break;
    }
    this.storePending(file, req);
    const message = `The document couldn't be saved yet (${lastFailure}); retrying.`;
    for (const o of this.state.sessionsOf(file.fileKey)) if (o.generation === file.generation) this.events.send(o.sid, { type: 'save-failed', message, retrying: true });
    return { status: 'retrying', message };
  }

  // ---------------------------------------------------------------- failed saves, retried

  private pendingPath(fileKey: string): string {
    return join(this.pendingDir, createHash('sha256').update(fileKey).digest('hex').slice(0, 32));
  }

  private storePending(file: FileState, req: Pick<SaveRequest, 'bytes' | 'rev' | 'reason' | 'force'>): void {
    const base = this.pendingPath(file.fileKey);
    writeFileSync(`${base}.bin.tmp`, req.bytes, { mode: 0o600 });
    renameSync(`${base}.bin.tmp`, `${base}.bin`);
    writeFileSync(`${base}.json`, JSON.stringify({ fileKey: file.fileKey, generation: file.generation, rev: req.rev, force: req.force, at: this.now() }), { mode: 0o600 });
    this.scheduleRetry();
  }

  private removePending(fileKey: string): void {
    const base = this.pendingPath(fileKey);
    rmSync(`${base}.bin`, { force: true });
    rmSync(`${base}.json`, { force: true });
  }

  private scheduleRetry(): void {
    if (this.retryTimer) return;
    this.retryTimer = setTimeout(() => {
      this.retryTimer = null;
      void this.retryPending();
    }, RETRY_EVERY_MS);
    this.retryTimer.unref?.();
  }

  /** Try every stored failed save again (as the newest editor with a valid token). */
  async retryPending(): Promise<void> {
    let left = false;
    for (const name of readdirSync(this.pendingDir).filter((n) => n.endsWith('.json'))) {
      let meta: { fileKey: string; generation: number; rev: number; force: boolean };
      try {
        meta = JSON.parse(readFileSync(join(this.pendingDir, name), 'utf8'));
      } catch {
        continue;
      }
      await this.state.withFile(meta.fileKey, async () => {
        const file = this.state.files.get(meta.fileKey);
        if (!file || file.generation !== meta.generation || (meta.rev <= file.persistedRev && !meta.force)) return this.removePending(meta.fileKey);
        const editor = this.state
          .sessionsOf(file.fileKey)
          .filter((s) => s.role === 'edit' && s.generation === file.generation && s.tokenTtl > this.now())
          .sort((a, b) => b.lastSeen - a.lastSeen)[0];
        if (!editor) {
          left = true;
          return;
        }
        const bytes = new Uint8Array(readFileSync(`${this.pendingPath(file.fileKey)}.bin`));
        const result = await this.put(file, editor, { bytes, rev: meta.rev, reason: 'autosave', force: meta.force });
        if (result.status !== 'saved') left = true;
      });
    }
    if (left) this.scheduleRetry();
  }

  // ---------------------------------------------------------------- conflicts and restores

  /** Someone chose how to settle a conflict: overwrite with the room's copy, or reload the file. */
  async resolveConflict(sid: string, choice: 'overwrite' | 'reload'): Promise<void> {
    const s = this.session(sid);
    if (s.role !== 'edit') throw new WopiError(403, 'Only an editor can settle a conflict');
    await this.state.withFile(s.fileKey, async () => {
      const file = this.state.files.get(s.fileKey);
      if (!file || file.generation !== s.generation) return;
      if (choice === 'reload') await this.newGeneration(file, 'conflict-reload');
      // Overwrite: the page saves next with `force`; until then the conflict stands.
    });
  }

  /** The page flushed its edits and Nextcloud is about to restore a version: hold saves, and once
   * the file changes, move everyone to a new room loaded from the restored file. */
  async beginRestore(sid: string): Promise<void> {
    const s = this.session(sid);
    const file = this.state.files.get(s.fileKey);
    if (!file) return;
    const before = (await this.wopi.checkFileInfo(this.wopi.parse(s.wopiSrc), s.token)).LastModifiedTime;
    file.restoring = true;
    this.state.changed();
    void this.awaitRestore(s, file, before);
  }

  private async awaitRestore(s: Session, file: FileState, before: string | undefined): Promise<void> {
    const end = this.now() + RESTORE_WAIT_MS;
    let changed = false;
    while (this.now() < end) {
      await new Promise((r) => setTimeout(r, 1000));
      try {
        const info = await this.wopi.checkFileInfo(this.wopi.parse(s.wopiSrc), s.token);
        if (info.LastModifiedTime !== before) {
          changed = true;
          break;
        }
      } catch {}
    }
    await this.state.withFile(file.fileKey, async () => {
      file.restoring = false;
      if (changed) await this.newGeneration(file, 'version-restored');
      else for (const o of this.state.sessionsOf(file.fileKey)) this.events.send(o.sid, { type: 'notice', message: "The version wasn't restored." });
      this.state.changed();
    });
  }

  // ---------------------------------------------------------------- housekeeping

  /** Rooms with edits Nextcloud doesn't have and nobody in them (the last tab closed early). */
  async roomsWithUnsavedOps(): Promise<number> {
    let n = 0;
    for (const file of this.state.files.values()) {
      const room = await this.relay.inspect(file.app, Office.roomId(file));
      if (room && room.people.length === 0 && room.rev > file.persistedRev) n++;
    }
    return n;
  }

  /** Drop rooms that are empty, fully saved and idle; forget files with nothing left. */
  async collectGarbage(): Promise<void> {
    this.state.expire(this.now());
    for (const file of [...this.state.files.values()]) {
      if (this.now() - file.lastActivity < this.opts.roomGcMs) continue;
      if (this.state.sessionsOf(file.fileKey).some((s) => this.now() - s.lastSeen < this.opts.roomGcMs)) continue;
      await this.state.withFile(file.fileKey, async () => {
        const room = await this.relay.inspect(file.app, Office.roomId(file));
        if (room && (room.people.length > 0 || room.rev > file.persistedRev)) return;
        if (room && !(await this.relay.dropRoom(file.app, Office.roomId(file)))) return;
        this.state.files.delete(file.fileKey);
        this.state.changed();
      });
    }
  }
}

export type { WopiSource };
