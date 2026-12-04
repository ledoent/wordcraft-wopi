import { mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { verifyToken } from 'craft-collab-embed/relay/token.mjs';
import type { RelayRoomInfo } from 'craft-collab-embed/relay/server.mjs';
import { EventHub, type HostEvent } from '../../src/events.js';
import { Office, OpenRefused, tokenExpiry, type RelayLike, type WopiLike } from '../../src/office.js';
import { State } from '../../src/state.js';
import { parseWopiSrc, type FileInfo, type PutOptions, type PutResult } from '../../src/wopi-client.js';
import { docx, odt, pptx, withPart, xlsx } from './fixtures.js';

const ALLOWED = ['http://nc.test'];
const SRC = 'http://nc.test/index.php/apps/richdocuments/wopi/files/42_ocx';
const SECRET = 'office-test-secret-0123456789';

/** Nextcloud as far as the shim can tell: per-token file info and a file with an mtime. */
class FakeNextcloud implements WopiLike {
  mtime = '2026-11-30T10:00:00.000000Z';
  content: Uint8Array = new Uint8Array();
  /** Per access token: what CheckFileInfo says (merged over the defaults). */
  info = new Map<string, Partial<FileInfo>>();
  puts: Array<{ token: string; opts: PutOptions; bytes: Uint8Array }> = [];
  /** Status to answer the next PutFile calls with, per token (default: compare timestamps). */
  putStatus = new Map<string, number[]>();
  relative: string[] = [];
  /** GetFile calls. */
  gets = 0;
  /** What the template URL serves. */
  template: Promise<Uint8Array> = docx('template');
  private tick = 0;

  parse(raw: string) {
    return parseWopiSrc(raw, ALLOWED);
  }
  async checkFileInfo(_src: unknown, token: string): Promise<FileInfo> {
    return { BaseFileName: 'Plan.docx', UserId: `user-${token}`, UserFriendlyName: `User ${token}`, UserCanWrite: true, LastModifiedTime: this.mtime, PostMessageOrigin: 'http://nc.test/', ...this.info.get(token) };
  }
  async getFile(): Promise<Uint8Array> {
    this.gets++;
    return this.content;
  }
  async getTemplate(): Promise<Uint8Array> {
    return this.template;
  }
  async putFile(_src: unknown, token: string, bytes: Uint8Array, opts: PutOptions = {}): Promise<PutResult> {
    this.puts.push({ token, opts, bytes });
    const forced = this.putStatus.get(token)?.shift();
    if (forced && forced !== 200) return { status: forced, conflict: forced === 409 };
    if (opts.timestamp && opts.timestamp !== this.mtime) return { status: 409, conflict: true };
    this.content = bytes;
    this.mtime = `2026-11-30T10:00:${String(++this.tick).padStart(2, '0')}.000000Z`;
    return { status: 200, lastModifiedTime: this.mtime };
  }
  async putRelativeFile(_src: unknown, _token: string, _bytes: Uint8Array, name: string) {
    this.relative.push(name);
    return { status: 200, name };
  }
  /** Someone edits the file elsewhere (desktop sync, WebDAV). */
  changeElsewhere() {
    this.mtime = `2026-11-30T11:${String(++this.tick).padStart(2, '0')}:00.000000Z`;
  }
}

/** The relay's rooms, keyed as it keys them: by app and document. */
class FakeRelay implements RelayLike {
  rooms = new Map<string, RelayRoomInfo>();
  dropped: string[] = [];
  async inspect(app: string, doc: string) {
    return this.rooms.get(`${app}/${doc}`) ?? null;
  }
  async dropRoom(app: string, doc: string) {
    if ((this.rooms.get(`${app}/${doc}`)?.people.length ?? 0) > 0) return false;
    this.rooms.delete(`${app}/${doc}`);
    this.dropped.push(`${app}/${doc}`);
    return true;
  }
  closeAll() {
    return 0;
  }
  kick() {
    return 0;
  }
  /** A room with a snapshot at `rev` and `people` in it. */
  set(doc: string, rev: number, people = 0, app = 'docs') {
    this.rooms.set(`${app}/${doc}`, { rev, savedRev: rev, lastSaved: null, hasSnapshot: true, people: Array.from({ length: people }, (_, i) => ({ client: `c${i}`, sub: `s${i}`, name: `P${i}`, role: 'edit' as const, color: i })) });
  }
}

class RecordingHub extends EventHub {
  sent: Array<{ sid: string; event: HostEvent }> = [];
  /** Sessions with a page open (listening for events). */
  open = new Set<string>();
  override send(sid: string, event: HostEvent) {
    this.sent.push({ sid, event });
  }
  override connected(sid: string) {
    return this.open.has(sid);
  }
}

let dir: string;
let nc: FakeNextcloud;
let relay: FakeRelay;
let hub: RecordingHub;
let state: State;
let office: Office;
let clock: number;

beforeEach(async () => {
  dir = mkdtempSync(join(tmpdir(), 'wc-office-'));
  nc = new FakeNextcloud();
  nc.content = await docx('original');
  relay = new FakeRelay();
  hub = new RecordingHub();
  state = new State(dir, Buffer.alloc(32, 7));
  clock = Date.parse('2026-11-30T10:00:00Z');
  office = new Office(state, nc, relay, hub, { relaySecret: SECRET, dataDir: dir, roomGcMs: 3600_000, apps: new Set(['docs', 'sheets', 'slides']), now: () => clock });
});
afterEach(() => {
  state.flush(); // write now and cancel the coalescing timer, which would otherwise fire into a removed folder
  rmSync(dir, { recursive: true, force: true });
});

const open = (token: string, extra: Partial<Parameters<Office['open']>[0]> = {}) =>
  office.open({ wopiSrc: SRC, accessToken: token, accessTokenTtl: clock + 3600_000, lang: 'en', readonly: false, closeButton: true, ...extra });
const later = (ms: number) => (clock += ms);

describe('opening', () => {
  it('gives editors a co-editing session and viewers a standalone one when nobody is editing', async () => {
    const { session: e } = await open('a');
    expect([e.role, e.mode, e.generation, e.fileKey]).toEqual(['edit', 'collab', 1, 'ocx:42']);
    nc.info.set('v', { UserCanWrite: false });
    const { session: v } = await open('v');
    expect([v.role, v.mode]).toEqual(['view', 'standalone']);
    expect((await open('r', { readonly: true })).session.role).toBe('view');
  });

  it('lets a viewer join a room people are editing in', async () => {
    await open('a');
    relay.set('ocx:42:g1', 3, 1);
    nc.info.set('v', { UserCanWrite: false });
    expect((await open('v')).session.mode).toBe('collab');
  });

  it('opens an old version standalone and read only, even with a writable token', async () => {
    const { session } = await office.open({ wopiSrc: `${SRC}_7`, accessToken: 'a', accessTokenTtl: 0, lang: 'en', readonly: false, closeButton: false });
    expect([session.role, session.mode, session.version]).toEqual(['view', 'standalone', '7']);
  });

  it('offers Nextcloud’s Share and Versions as richdocuments allows: not to link guests, not on old versions', async () => {
    nc.info.set('u', { EnableShare: true });
    const { session: user } = await open('u', { revisionHistory: true });
    expect([user.share, user.versions]).toEqual([true, true]);
    nc.info.set('n', { EnableShare: false });
    const { session: plain } = await open('n');
    expect([plain.share, plain.versions]).toEqual([false, false]);
    nc.info.set('g', { EnableShare: true, IsAnonymousUser: true, UserId: 'Guest-1' });
    const { session: guest } = await open('g', { revisionHistory: true });
    expect([guest.share, guest.versions]).toEqual([false, false]);
    nc.info.set('o', { EnableShare: true });
    const { session: old } = await open('o', { wopiSrc: `${SRC}_7`, revisionHistory: true });
    expect([old.share, old.versions]).toEqual([false, false]);
  });

  it('refuses what it cannot honour: secure view, hidden downloads, other formats', async () => {
    nc.info.set('w', { WatermarkText: 'CONFIDENTIAL' });
    await expect(open('w')).rejects.toBeInstanceOf(OpenRefused);
    nc.info.set('h', { DisableExport: true, HideExportOption: true });
    await expect(open('h')).rejects.toBeInstanceOf(OpenRefused);
    nc.info.set('x', { BaseFileName: 'Scores.ods' });
    await expect(open('x')).rejects.toThrow("WordCraft can't open .ods files yet. It opens .docx, .odt, .xlsx and .pptx files.");
  });

  it('refuses a format whose editor isn’t installed', async () => {
    const docsOnly = new Office(state, nc, relay, hub, { relaySecret: SECRET, dataDir: dir, roomGcMs: 3600_000, apps: new Set(['docs']), now: () => clock });
    nc.info.set('x', { BaseFileName: 'Budget.xlsx' });
    nc.content = await xlsx();
    await expect(docsOnly.open({ wopiSrc: SRC, accessToken: 'x', accessTokenTtl: 0, lang: 'en', readonly: false, closeButton: false })).rejects.toThrow(/\.xlsx files yet\. It opens \.docx and \.odt/);
  });

  it('opens .xlsx in Craft Sheets: its rooms, join tokens and clean-up are the sheets app’s', async () => {
    nc.info.set('s', { BaseFileName: 'Budget.xlsx' });
    nc.content = await xlsx();
    const { session } = await open('s');
    expect([session.app, session.ext, session.mode]).toEqual(['sheets', 'xlsx', 'collab']);
    const claims = verifyToken(SECRET, (office.joinToken(session.sid) as { token: string }).token, Math.floor(clock / 1000));
    expect(claims).toMatchObject({ doc: 'ocx:42:g1', app: 'sheets' });
    relay.set('ocx:42:g1', 2, 0, 'sheets');
    expect(await office.roomsWithUnsavedOps()).toBe(1);
    const r = await office.save(session.sid, { bytes: await xlsx('saved'), name: 'Budget.xlsx', saveAs: false, rev: 2, reason: 'autosave', force: false });
    expect(r).toEqual({ status: 'saved', rev: 2 });
    expect(await office.roomsWithUnsavedOps()).toBe(0);
  });

  it('opens .pptx in Craft Slides, and lets only a .pptx replace it', async () => {
    nc.info.set('p', { BaseFileName: 'Deck.pptx' });
    nc.content = await pptx();
    const { session } = await open('p');
    expect([session.app, session.ext]).toEqual(['slides', 'pptx']);
    const base = { saveAs: false, rev: 1, reason: 'autosave' as const, force: false, name: 'Deck.pptx' };
    // Craft Slides' own format is a zip too, but no .pptx: it never reaches the file.
    expect(await office.save(session.sid, { ...base, bytes: new TextEncoder().encode('PK deckcraft'), name: 'deck.deckcraft' })).toEqual({ status: 'download' });
    expect((await office.save(session.sid, { ...base, bytes: await pptx() })).status).toBe('saved');
  });

  it('won’t load a damaged file into a new room: an editor would show it empty and autosave that over it', async () => {
    nc.content = new TextEncoder().encode('not a zip at all');
    await expect(open('a')).rejects.toThrow(/damaged \(it isn't a \.docx file inside\)/);
    nc.content = await withPart(await docx(), 'word/document.xml', '<w:document><w:body><w:p>');
    await expect(open('a')).rejects.toThrow(/damaged \(its word\/document\.xml is cut short or broken\)/);
    expect(state.sessions.size).toBe(0);
    // A viewer opens it on its own (nothing can be saved), and an existing room isn't re-read.
    nc.info.set('v', { UserCanWrite: false });
    expect((await open('v')).session.mode).toBe('standalone');
    relay.set('ocx:42:g1', 1, 1);
    expect((await open('b')).session.mode).toBe('collab');
  });

  it('hands the page the bytes it checked, instead of reading the file twice', async () => {
    const { session } = await open('a');
    expect(nc.gets).toBe(1);
    expect(await office.contents(session.sid)).toEqual(nc.content);
    expect(nc.gets).toBe(1);
    await office.contents(session.sid);
    expect(nc.gets).toBe(2);
  });

  it('checks the file again for a page that asks for it too late to use the checked bytes', async () => {
    const { session } = await open('a');
    later(91_000);
    nc.content = new TextEncoder().encode('replaced by something broken');
    await expect(office.contents(session.sid)).rejects.toThrow(/damaged \(it isn't a \.docx file inside\)/);
  });

  it('won’t load a damaged file into the new room it starts when the file changed elsewhere', async () => {
    const { session: a } = await open('a');
    relay.set('ocx:42:g1', 4, 0);
    await office.save(a.sid, { bytes: await docx('v4'), name: 'Plan.docx', saveAs: false, rev: 4, reason: 'autosave', force: false });
    nc.content = new TextEncoder().encode('uploaded over it, broken');
    nc.changeElsewhere();
    later(120_000);
    await expect(open('b')).rejects.toThrow(/damaged/);
  });

  it('a file renamed into another editor’s format starts over in its rooms, once nothing is unsaved', async () => {
    await open('a');
    relay.set('ocx:42:g1', 3, 1); // someone is still in the .docx room
    nc.info.set('s', { BaseFileName: 'Plan.xlsx' });
    nc.content = await xlsx();
    await expect(open('s')).rejects.toThrow(/still open under its old name/);
    relay.set('ocx:42:g1', 3, 0); // they left three edits, none saved
    await expect(open('s')).rejects.toThrow(/Rename it back and open it once to save them/);
    relay.set('ocx:42:g1', 0, 0); // everything saved
    const { session } = await open('s');
    expect([session.app, session.generation]).toEqual(['sheets', 2]);
    expect(relay.dropped).toEqual(['docs/ocx:42:g1']);
    expect(state.files.get('ocx:42')!.app).toBe('sheets');
  });

  it('keeps a file Nextcloud already made from a template of its own format, without copying it again', async () => {
    nc.info.set('t', { TemplateSource: 'http://nc.test/index.php/apps/richdocuments/wopi/template/9?access_token=tt' });
    nc.content = await docx('from the .dotx'); // Nextcloud writes the template's bytes into the new file
    const { session } = await open('t');
    expect(nc.puts).toHaveLength(0);
    expect(new TextDecoder().decode(await office.contents(session.sid))).toContain('from the .dotx');
  });

  it('fills an empty new file from its template (as coolwsd does), when the template is the file’s own format', async () => {
    nc.info.set('t', { TemplateSource: 'http://nc.test/index.php/apps/richdocuments/wopi/template/9?access_token=tt' });
    nc.content = new Uint8Array();
    await open('t');
    expect(nc.puts).toHaveLength(1);
    expect(nc.puts[0]!.opts.isModifiedByUser).toBe(false);
  });

  it('refuses a new file that still holds another format’s template, saying so rather than calling it damaged', async () => {
    nc.info.set('o', { BaseFileName: 'Letter.docx', TemplateSource: 'http://nc.test/index.php/apps/richdocuments/wopi/template/5?access_token=tt' });
    nc.content = await odt('text-template'); // a user's .ott, chosen for a new .docx
    await expect(open('o')).rejects.toThrow(/made from a template in another format, which WordCraft can't convert to \.docx/);
    expect(nc.puts).toHaveLength(0);
  });

  it('opens a new .odt made from a .ott: the same package under a template type', async () => {
    nc.info.set('o', { BaseFileName: 'Letter.odt', TemplateSource: 'http://nc.test/index.php/apps/richdocuments/wopi/template/5?access_token=tt' });
    nc.content = await odt('text-template');
    expect((await open('o')).session.ext).toBe('odt');
    expect(nc.puts).toHaveLength(0);
  });

  it('keeps richdocuments’ own blank file when the named template is ODF (a blank New spreadsheet names spreadsheet.ots)', async () => {
    nc.info.set('n', { BaseFileName: 'New.xlsx', Size: 4305, TemplateSource: 'http://nc.test/index.php/apps/richdocuments/wopi/template/3?access_token=tt' });
    nc.content = await xlsx();
    nc.template = odt('spreadsheet');
    const { session } = await open('n');
    expect(session.app).toBe('sheets');
    expect(nc.puts).toHaveLength(0);
    expect(nc.content).toEqual(await office.contents(session.sid));
  });

  it('refuses an empty file whose template it can’t turn into the file’s format', async () => {
    nc.info.set('e', { BaseFileName: 'From template.docx', Size: 0, TemplateSource: 'http://nc.test/index.php/apps/richdocuments/wopi/template/4?access_token=tt' });
    nc.content = new Uint8Array();
    nc.template = odt();
    await expect(open('e')).rejects.toThrow(/made from a template in another format/);
    expect(nc.puts).toHaveLength(0);
  });

  it('gives guests a stable relay identity of their own (Nextcloud gives them a new id each time)', async () => {
    nc.info.set('g', { IsAnonymousUser: true, UserId: 'Guest-123' });
    const { session } = await open('g');
    expect(session.sub).toMatch(/^guest-/);
    expect(session.sub).not.toBe('Guest-123');
  });
});

describe('rooms and generations', () => {
  it('starts a new room when the file changed elsewhere and the empty room has nothing unsaved', async () => {
    const { session: a } = await open('a');
    relay.set('ocx:42:g1', 4, 0);
    await office.save(a.sid, { bytes: await docx('v4'), name: 'Plan.docx', saveAs: false, rev: 4, reason: 'autosave', force: false });
    nc.changeElsewhere();
    later(120_000);
    const { session: b } = await open('b');
    expect(b.generation).toBe(2);
    expect(relay.dropped).toEqual(['docs/ocx:42:g1']);
    expect(hub.sent.some((s) => s.sid === a.sid && s.event.type === 'reload')).toBe(true);
  });

  it('starts a new room from the file when the empty room holds nothing Nextcloud lacks (a Ctrl+S ahead of the room)', async () => {
    // The person typed, pressed Ctrl+S and closed the tab: the save (rev 4) carried keystrokes the
    // room never received, so the file is ahead of the room. Reusing the room would show less.
    const { session: a } = await open('a');
    office.joinToken(a.sid);
    relay.set('ocx:42:g1', 4, 0);
    await office.save(a.sid, { bytes: await docx('typed and saved'), name: 'Plan.docx', saveAs: false, rev: 4, reason: 'user', force: false });
    later(20_000); // reopened straight away: a page that joined and closed is gone, however recent
    const { session: b } = await open('b');
    expect(b.generation).toBe(2);
    expect(relay.dropped).toEqual(['docs/ocx:42:g1']);
    expect(new TextDecoder().decode(await office.contents(b.sid))).toContain('typed and saved');
  });

  it('keeps a saved room while someone may still be on their way in: a page loading, or open and reconnecting', async () => {
    const { session: a } = await open('a'); // its page hasn't asked to join yet
    relay.set('ocx:42:g1', 4, 0);
    await office.save(a.sid, { bytes: await docx('v4'), name: 'Plan.docx', saveAs: false, rev: 4, reason: 'autosave', force: false });
    later(20_000);
    expect((await open('b')).session.generation).toBe(1);
    for (const s of state.sessionsOf('ocx:42')) office.joinToken(s.sid);
    hub.open.add(a.sid); // a's page is open, but the relay doesn't list them this moment
    later(120_000);
    expect((await open('c')).session.generation).toBe(1);
    expect(relay.dropped).toEqual([]);
    for (const s of state.sessionsOf('ocx:42')) office.joinToken(s.sid);
    hub.open.clear(); // every page joined, and every page has closed
    expect((await open('d')).session.generation).toBe(2);
  });

  it('keeps a room someone is in, or that holds edits Nextcloud lacks', async () => {
    const { session: a } = await open('a');
    relay.set('ocx:42:g1', 4, 1); // someone is still editing
    await office.save(a.sid, { bytes: await docx('v4'), name: 'Plan.docx', saveAs: false, rev: 4, reason: 'autosave', force: false });
    later(120_000);
    expect((await open('b')).session.generation).toBe(1);
    relay.set('ocx:42:g1', 6, 0); // they left two edits unsaved
    later(120_000);
    expect((await open('c')).session.generation).toBe(1);
    expect(relay.dropped).toEqual([]);
  });

  it('keeps a room with unsaved edits; the next save conflicts instead', async () => {
    const { session: a } = await open('a');
    relay.set('ocx:42:g1', 9, 0); // nine edits, none saved (the last tab closed early)
    nc.changeElsewhere();
    later(120_000);
    const { session: b } = await open('b');
    expect(b.generation).toBe(1);
    expect(relay.dropped).toEqual([]);
    const r = await office.save(b.sid, { bytes: await docx('room'), name: 'Plan.docx', saveAs: false, rev: 9, reason: 'autosave', force: false });
    expect(r.status).toBe('conflict');
    expect(hub.sent.filter((s) => s.event.type === 'conflict').map((s) => s.sid).sort()).toEqual([a.sid, b.sid].sort());
  });

  it('two opens at the same moment move the file to a new room once, not twice', async () => {
    await open('a');
    relay.set('ocx:42:g1', 0, 0);
    nc.changeElsewhere();
    later(120_000);
    const [x, y] = await Promise.all([open('b'), open('c')]);
    expect([x.session.generation, y.session.generation]).toEqual([2, 2]);
    expect(relay.dropped).toEqual(['docs/ocx:42:g1']);
  });

  it('issues join tokens for the session’s own room and role, and none for a stale generation', async () => {
    const { session: a } = await open('a');
    const t = office.joinToken(a.sid);
    expect('token' in t).toBe(true);
    const claims = verifyToken(SECRET, (t as { token: string }).token, Math.floor(clock / 1000));
    expect(claims).toMatchObject({ doc: 'ocx:42:g1', role: 'edit', app: 'docs', sub: 'user-a' });
    await office.resolveConflict(a.sid, 'reload');
    expect(office.joinToken(a.sid)).toEqual({ reload: true });
  });
});

describe('saving', () => {
  it('saves to Nextcloud with the mtime the room is based on, and records it', async () => {
    const { session } = await open('a');
    const before = nc.mtime;
    const r = await office.save(session.sid, { bytes: await docx('v1'), name: 'Plan.docx', saveAs: false, rev: 1, reason: 'autosave', force: false });
    expect(r).toEqual({ status: 'saved', rev: 1 });
    expect(nc.puts[0]!.opts).toMatchObject({ timestamp: before, isAutosave: true, isExitSave: false });
    expect(state.files.get('ocx:42')!.baseMtime).toBe(nc.mtime);
  });

  it('never lets an export, a copy or another format replace the file', async () => {
    const { session } = await open('a');
    const base = { saveAs: false, rev: 1, reason: 'user' as const, force: false };
    expect(await office.save(session.sid, { ...base, bytes: new TextEncoder().encode('%PDF'), name: 'Plan.pdf' })).toEqual({ status: 'download' });
    expect(await office.save(session.sid, { ...base, bytes: await odt(), name: 'Plan.docx' })).toEqual({ status: 'download' });
    expect(await office.save(session.sid, { ...base, bytes: await docx(), name: 'Plan.odt' })).toEqual({ status: 'download' });
    expect(await office.save(session.sid, { ...base, saveAs: true, bytes: await docx(), name: 'Plan (my copy).docx' })).toEqual({ status: 'saved-as', name: 'Plan (my copy).docx' });
    expect(nc.puts).toHaveLength(0);
  });

  it('never lets one OOXML format replace another, whatever the name says', async () => {
    nc.info.set('s', { BaseFileName: 'Budget.xlsx' });
    nc.content = await xlsx();
    const { session } = await open('s');
    const base = { saveAs: false, rev: 1, reason: 'user' as const, force: false, name: 'Budget.xlsx' };
    expect(await office.save(session.sid, { ...base, bytes: await docx() })).toEqual({ status: 'download' });
    expect(await office.save(session.sid, { ...base, bytes: await pptx() })).toEqual({ status: 'download' });
    expect((await office.save(session.sid, { ...base, bytes: await xlsx() })).status).toBe('saved');
    expect(nc.puts).toHaveLength(1);
  });

  it('refuses saves from viewers and old versions on the server, whatever the page sends', async () => {
    nc.info.set('v', { UserCanWrite: false });
    const { session: v } = await open('v');
    const { session: old } = await office.open({ wopiSrc: `${SRC}_3`, accessToken: 'a', accessTokenTtl: 0, lang: 'en', readonly: false, closeButton: false });
    for (const s of [v, old]) expect((await office.save(s.sid, { bytes: await docx(), name: 'Plan.docx', saveAs: false, rev: 5, reason: 'user', force: false })).status).toBe('refused');
    expect(nc.puts).toHaveLength(0);
  });

  it('drops an older revision once a newer one is in Nextcloud', async () => {
    const { session } = await open('a');
    await office.save(session.sid, { bytes: await docx('v5'), name: 'Plan.docx', saveAs: false, rev: 5, reason: 'autosave', force: false });
    const r = await office.save(session.sid, { bytes: await docx('v3'), name: 'Plan.docx', saveAs: false, rev: 3, reason: 'close', force: false });
    expect(r).toEqual({ status: 'skipped', rev: 5 });
    expect(nc.puts).toHaveLength(1);
  });

  it('refuses a save from a session of an old room generation', async () => {
    const { session: a } = await open('a');
    await office.resolveConflict(a.sid, 'reload');
    expect((await office.save(a.sid, { bytes: await docx(), name: 'Plan.docx', saveAs: false, rev: 1, reason: 'autosave', force: false })).status).toBe('reload');
  });

  it('after a conflict, saves wait for a choice; Keep mine overwrites without the timestamp', async () => {
    const { session } = await open('a');
    nc.changeElsewhere();
    expect((await office.save(session.sid, { bytes: await docx('mine'), name: 'Plan.docx', saveAs: false, rev: 1, reason: 'autosave', force: false })).status).toBe('conflict');
    expect((await office.save(session.sid, { bytes: await docx('mine'), name: 'Plan.docx', saveAs: false, rev: 2, reason: 'autosave', force: false })).status).toBe('conflict');
    await office.resolveConflict(session.sid, 'overwrite');
    const r = await office.save(session.sid, { bytes: await docx('mine'), name: 'Plan.docx', saveAs: false, rev: 2, reason: 'user', force: true });
    expect(r.status).toBe('saved');
    expect(nc.puts.at(-1)!.opts.timestamp).toBeUndefined();
    expect(state.files.get('ocx:42')!.conflict).toBe(false);
  });

  it('when the saver’s token is refused, saves with another editor’s', async () => {
    const { session: a } = await open('a');
    later(1000);
    await open('b');
    nc.putStatus.set('a', [401]);
    const r = await office.save(a.sid, { bytes: await docx(), name: 'Plan.docx', saveAs: false, rev: 1, reason: 'autosave', force: false });
    expect(r.status).toBe('saved');
    expect(nc.puts.map((p) => p.token)).toEqual(['a', 'b']);
    expect(hub.sent.some((s) => s.sid === a.sid && s.event.type === 'token-expired')).toBe(true);
  });

  it('keeps a save Nextcloud refused for now (locked) and stores it on a later retry', async () => {
    const { session } = await open('a');
    nc.putStatus.set('a', [423]);
    const r = await office.save(session.sid, { bytes: await docx('kept'), name: 'Plan.docx', saveAs: false, rev: 2, reason: 'autosave', force: false });
    expect(r.status).toBe('retrying');
    expect(readdirSync(join(dir, 'pending'))).toHaveLength(2);
    await office.retryPending();
    expect(state.files.get('ocx:42')!.persistedRev).toBe(2);
    expect(readdirSync(join(dir, 'pending'))).toHaveLength(0);
  });

  it('remembers sessions (tokens encrypted) and file state across a restart', async () => {
    const { session } = await open('a');
    await office.save(session.sid, { bytes: await docx(), name: 'Plan.docx', saveAs: false, rev: 3, reason: 'autosave', force: false });
    state.flush();
    const again = new State(dir, Buffer.alloc(32, 7));
    expect(again.sessions.get(session.sid)!.token).toBe('a');
    expect(again.files.get('ocx:42')!.persistedRev).toBe(3);
    const wrongKey = new State(dir, Buffer.alloc(32, 8));
    expect(wrongKey.sessions.size).toBe(0);
  });

  it('reads state written before Sheets as Docs', async () => {
    const { session } = await open('a');
    state.flush();
    for (const name of ['sessions.json', 'files.json']) {
      const path = join(dir, 'state', name);
      const rows = JSON.parse(readFileSync(path, 'utf8')) as Array<Record<string, unknown>>;
      writeFileSync(path, JSON.stringify(rows.map(({ app: _app, ...rest }) => rest)));
    }
    const again = new State(dir, Buffer.alloc(32, 7));
    expect(again.sessions.get(session.sid)!.app).toBe('docs');
    expect(again.files.get('ocx:42')!.app).toBe('docs');
  });
});

describe('token expiry', () => {
  it('reads epoch ms, epoch seconds and durations, never a date in 1970', () => {
    const now = Date.parse('2026-11-30T10:00:00Z');
    expect(tokenExpiry(now + 5000, now)).toBe(now + 5000);
    expect(tokenExpiry(Math.floor(now / 1000) + 3600, now)).toBe(Math.floor(now / 1000) * 1000 + 3_600_000);
    expect(tokenExpiry(36_000_000, now)).toBe(now + 36_000_000);
    expect(tokenExpiry(0, now)).toBeGreaterThan(now);
  });
});
