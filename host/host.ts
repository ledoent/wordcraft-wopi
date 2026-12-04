// The page richdocuments frames. It speaks richdocuments' postMessage protocol to Nextcloud (as
// Collabora's page would), runs the suite's editor for the file (Craft Docs, Sheets or Slides)
// through the craft-collab-embed SDK in a same-origin iframe, and sends saves to the shim, which
// stores them in Nextcloud over WOPI.

import { createEditor, type CraftEditor } from 'craft-collab-embed';
import { gatedWebSocket, SaveGate, type Upload } from './save-gate.js';
import { storable } from './storable.js';

interface Config {
  kind: 'edit' | 'unsupported' | 'error';
  message?: string;
  postMessageOrigin?: string;
  sid?: string;
  mode?: 'collab' | 'standalone';
  role?: 'edit' | 'view';
  baseFileName?: string;
  ext?: string;
  app?: 'docs' | 'sheets' | 'slides';
  name?: string;
  lang?: string;
  closeButton?: boolean;
  share?: boolean;
  versions?: boolean;
  tokenTtl?: number;
  relayUrl?: string;
  editorSrc?: string;
  webgl?: boolean;
}

const cfg = JSON.parse(document.getElementById('wc-config')!.textContent!) as Config;
const $ = <T extends HTMLElement>(id: string) => document.getElementById(id) as T;

// ------------------------------------------------------------------ richdocuments channel

const ncOrigin = (() => {
  try {
    return new URL(cfg.postMessageOrigin!).origin;
  } catch {
    return null;
  }
})();

/** Post to Nextcloud. richdocuments drops a message without a `Values` object. */
function post(MessageId: string, Values: Record<string, unknown> = {}): void {
  if (!ncOrigin || window.parent === window) return;
  window.parent.postMessage(JSON.stringify({ MessageId, SendTime: Date.now(), Values }), ncOrigin);
}

const handlers = new Map<string, (values: Record<string, unknown>) => void>();
window.addEventListener('message', (event) => {
  if (event.origin !== ncOrigin || event.source !== window.parent || typeof event.data !== 'string') return;
  let msg: { MessageId?: string; Values?: Record<string, unknown> };
  try {
    msg = JSON.parse(event.data);
  } catch {
    return;
  }
  if (msg.MessageId) handlers.get(msg.MessageId)?.(msg.Values ?? {});
});

post('App_LoadingStatus', { Status: 'Frame_Ready' });

function failLoad(message: string): void {
  // Collabora's way of saying "couldn't load": richdocuments shows `errorMsg` and stops waiting.
  post('Action_Load_Resp', { success: false, errorMsg: message, errorType: 'websocketloadfailed' });
  $('wc-loading').textContent = message;
}

if (cfg.kind !== 'edit') {
  failLoad(cfg.message ?? "This document can't be opened here.");
} else {
  void run().catch((e: unknown) => failLoad(e instanceof Error ? e.message : String(e)));
}

// ------------------------------------------------------------------ the editor

async function run(): Promise<void> {
  const sid = cfg.sid!;
  const api = (path: string) => `/api/session/${encodeURIComponent(sid)}/${path}`;
  const status = $('wc-status');
  const banner = $('wc-banner');
  $('wc-bar').hidden = false;

  const say = (text: string) => (status.textContent = text);
  function showBanner(text: string, actions: Array<[string, () => void]> = []): void {
    $('wc-banner-text').textContent = text;
    const box = $('wc-banner-actions');
    box.replaceChildren(
      ...actions.map(([label, fn]) => {
        const b = document.createElement('button');
        b.type = 'button';
        b.textContent = label;
        b.addEventListener('click', fn);
        return b;
      }),
    );
    banner.hidden = false;
  }
  const hideBanner = () => (banner.hidden = true);

  const collab = cfg.mode === 'collab';
  const editing = collab && cfg.role === 'edit';
  let currentRev = 0;
  let persistedRev = 0;
  /** Edits this editor made that the relay hasn't confirmed yet (not in `currentRev`). */
  let pending = 0;
  let loaded = false;

  const reopen = () => location.replace(`/browser/wc/reopen/${encodeURIComponent(sid)}`);

  // Saves go to the shim; it answers what happened to them. For the editor's own saves this runs
  // inside the save gate's upload (after `Saved{rev}` is known, before it is let through), so a
  // Craft Slides save exported as .pptx here is still the save that `Saved` waits for. saveNow (✕,
  // restore, Ctrl+S) calls it too.
  async function upload(handed: Upload, rev: number, opts: { reason?: string; force?: boolean } = {}): Promise<boolean> {
    let file: Upload;
    try {
      file = await storable(handed, {
        baseFileName: cfg.baseFileName!,
        pptx: async () => {
          say('Saving…');
          return (await editor.getDocument('pptx')).blob.arrayBuffer();
        },
      });
    } catch {
      say('Not saved');
      showBanner("The presentation couldn't be exported for saving; WordCraft keeps trying.");
      return false;
    }
    if (!editing) return downloadLocally(file);
    // An export or a copy in another format never goes near the file: download it.
    if (!file.saveAs && file.name.split('.').pop()?.toLowerCase() !== cfg.ext) return downloadLocally(file);
    say('Saving…');
    let res: Response;
    try {
      res = await fetch(api('save'), {
        method: 'POST',
        headers: {
          'Content-Type': 'application/octet-stream',
          'X-Save-Name': encodeURIComponent(file.name),
          'X-Save-As': String(file.saveAs),
          'X-Save-Rev': String(rev),
          'X-Save-Reason': opts.reason ?? 'autosave',
          'X-Save-Force': String(Boolean(opts.force)),
        },
        body: file.bytes,
      });
    } catch {
      say('Offline: not saved');
      return false;
    }
    const result = (await res.json().catch(() => ({}))) as { status?: string; rev?: number; name?: string; message?: string };
    switch (result.status) {
      case 'saved':
      case 'skipped':
        persistedRev = Math.max(persistedRev, result.rev ?? rev);
        say('Saved');
        post('Doc_ModifiedStatus', { Modified: false });
        return true;
      case 'saved-as':
        say(`Saved a copy as ${result.name}`);
        return false;
      case 'download':
        return downloadLocally(file);
      case 'conflict':
        showConflict();
        return false;
      case 'reload':
        reopen();
        return false;
      default:
        say('Not saved');
        showBanner(result.message ?? "The document couldn't be saved; WordCraft keeps trying.");
        return false;
    }
  }

  function downloadLocally(file: Upload): boolean {
    const url = URL.createObjectURL(new Blob([file.bytes]));
    const a = document.createElement('a');
    a.href = url;
    a.download = file.name;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 10_000);
    return false;
  }

  function showConflict(): void {
    showBanner('This document was changed outside WordCraft since it was opened.', [
      [
        'Keep my version',
        () =>
          void (async () => {
            hideBanner();
            await fetch(api('conflict'), { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ choice: 'overwrite' }) });
            await saveNow('user', true);
          })(),
      ],
      [
        'Load the other version',
        () =>
          void (async () => {
            hideBanner();
            await fetch(api('conflict'), { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ choice: 'reload' }) });
          })(),
      ],
    ]);
  }

  /** Wait (up to `ms`) until the relay has confirmed this editor's own edits. Until then they are
   * not in `currentRev`, and a save decided on revisions alone would leave them out. */
  async function settled(ms = 10_000): Promise<void> {
    const end = Date.now() + ms;
    while (pending > 0 && Date.now() < end) await new Promise((r) => setTimeout(r, 100));
  }

  /** Save what the editor shows now, in the file's own format. */
  async function saveNow(reason: string, force = false): Promise<boolean> {
    if (!editing || !loaded) return true;
    await settled();
    if (!force && pending === 0 && currentRev <= persistedRev) return true;
    const { blob, name } = await editor.getDocument(cfg.ext as Parameters<CraftEditor['getDocument']>[0]);
    const bytes = await blob.arrayBuffer();
    return upload({ bytes, name: name.endsWith(`.${cfg.ext}`) ? name : cfg.baseFileName!, saveAs: false }, currentRev, { reason, force });
  }

  const gate = new SaveGate((file, rev) => upload(file, rev), () => currentRev, () => settled());

  // `collab.WebSocket` is a CollabLink option the SDK's typings leave out (craft-collab-embed.js:493).
  type Options = NonNullable<Parameters<typeof createEditor>[1]>;
  const editor: CraftEditor = createEditor($('wc-editor'), {
    app: cfg.app ?? 'docs',
    src: cfg.editorSrc,
    document: api('contents'),
    documentName: cfg.baseFileName,
    author: cfg.name,
    language: cfg.lang,
    webgl: Boolean(cfg.webgl) || !('gpu' in navigator),
    guardUnload: false,
    readyTimeout: 120_000,
    // Exporting a large deck or document (getDocument) can take longer than the SDK's 30 s default.
    callTimeout: 120_000,
    title: cfg.baseFileName,
    ...(collab
      ? {
          collab: {
            url: cfg.relayUrl!,
            token: async () => {
              const res = await fetch(api('token'));
              if (res.status === 409) {
                reopen();
                throw new Error('This document moved on; reloading');
              }
              if (!res.ok) throw new Error(`no join token (HTTP ${res.status})`);
              return ((await res.json()) as { token: string }).token;
            },
            WebSocket: gatedWebSocket(gate),
          },
        }
      : {}),
  } as Options);
  $('wc-loading').remove();

  // Links the editor opens go through window.open in its frame, which is on this page's origin: a
  // hyperlink in the document, and the suite's own Help › Community and About links. Web and mail
  // links open in a new tab that can't reach back into the editor (noopener); other schemes
  // (javascript:, data:, file:) and the suite's project pages, which aren't this site's help, open
  // nothing.
  let blockedLinks = 0;
  guardLinks($('wc-editor').querySelector('iframe'), () => {
    blockedLinks++;
    say("That link isn't opened here");
  });

  // Ctrl+S in Craft Sheets and Craft Slides is the page's to handle. While co-editing, Craft Sheets
  // 2.0.0 has answered it with "no file system in the browser" (seen in CI) instead of handing the
  // page the file; Craft Slides hands over its own .deckcraft, to be exported again as .pptx and
  // sent as an autosave even when nothing changed. The editor runs in a same-origin frame, so the
  // page hears the key first and saves through the API, as ✕ does: one export, none if unchanged.
  if (cfg.app === 'sheets' || cfg.app === 'slides') {
    const frame = $('wc-editor').querySelector('iframe');
    const onKey = (e: KeyboardEvent) => {
      // Plain Ctrl+S only: Ctrl+Shift+S and the like stay the editor's.
      if (!(e.ctrlKey || e.metaKey) || e.shiftKey || e.altKey || e.key.toLowerCase() !== 's') return;
      e.preventDefault();
      e.stopImmediatePropagation();
      void saveNow('user').catch(() => say('Not saved'));
    };
    // The same function each time, so a window that is listened to twice (the frame keeps its
    // window when it leaves the initial blank page) still saves once.
    const listen = () => frame?.contentWindow?.addEventListener('keydown', onKey, true);
    frame?.addEventListener('load', listen);
    listen();
  }

  editor.addEventListener('save', (event) => {
    const { name, bytes, saveAs } = (event as CustomEvent<Upload>).detail;
    void gate.onSave({ name, bytes, saveAs });
  });
  editor.addEventListener('error', (event) => {
    const error = (event as CustomEvent<{ error: Error }>).detail.error;
    if (!loaded) failLoad(error.message);
    else showBanner(error.message);
  });
  editor.addEventListener('collab', (event) => {
    const d = (event as CustomEvent<{ connected: boolean; pending: number; rev: number | null; people: number }>).detail;
    if (d.rev !== null) currentRev = d.rev;
    pending = d.pending;
    $('wc-people').textContent = d.people > 1 ? `${d.people} people editing` : '';
    if (!d.connected && loaded) say('Reconnecting…');
    if (d.rev !== null && !loaded) documentLoaded();
    if (loaded && (currentRev > persistedRev || pending > 0)) post('Doc_ModifiedStatus', { Modified: true });
  });

  function documentLoaded(): void {
    if (loaded) return;
    loaded = true;
    // Craft Sheets 2.0.0 accepts setReadOnly but still lets cells be typed into. Nothing a viewer
    // types is saved or shared either way (the shim refuses their saves, the relay their edits),
    // and the status says so.
    if (cfg.role !== 'edit') void editor.setReadOnly(true);
    post('App_LoadingStatus', { Status: 'Document_Loaded', DocumentLoadedTime: Date.now() });
    say(cfg.role === 'edit' ? '' : "Read only: changes aren't saved");
  }

  if (!collab) {
    // One person, read only: loaded once the document opened.
    await editor.getText();
    documentLoaded();
  }

  // Close: save first (Nextcloud removes the frame without warning), then ask Nextcloud to close.
  const close = $<HTMLButtonElement>('wc-close');
  if (cfg.closeButton) close.hidden = false;
  close.addEventListener('click', () => {
    close.disabled = true;
    void (async () => {
      const ok = await saveNow('close').catch(() => false);
      if (ok) return post('UI_Close');
      close.disabled = false;
      showBanner("Your latest changes aren't saved yet.", [['Close anyway', () => post('UI_Close')]]);
    })();
  });

  // Nextcloud's own sharing and version history, in its sidebar beside the document, as
  // Collabora's Share and Version history buttons do. The editors' own Share (an export page) and
  // Version history (the editor's in-session list) don't know about Nextcloud. richdocuments says
  // when each applies: no sharing for link guests or old versions (EnableShare), versions only for
  // signed-in people (revisionhistory).
  const share = $<HTMLButtonElement>('wc-share');
  share.hidden = !cfg.share;
  share.addEventListener('click', () => post('UI_Share'));
  const versions = $<HTMLButtonElement>('wc-versions');
  versions.hidden = !cfg.versions;
  versions.addEventListener('click', () => post('UI_FileVersions'));

  // Nextcloud is about to restore a version: save, tell the shim, then let Nextcloud go ahead.
  handlers.set('Host_VersionRestore', (values) => {
    if (values.Status !== 'Pre_Restore') return;
    void (async () => {
      await saveNow('restore').catch(() => false);
      await fetch(api('restore'), { method: 'POST' }).catch(() => undefined);
      post('App_VersionRestore', { Status: 'Pre_Restore_Ack' });
      say('Restoring a version…');
    })();
  });

  // richdocuments 12 hands keyboard focus back to the office frame (after its own dialogs, say).
  handlers.set('Grab_Focus', () => $('wc-editor').querySelector('iframe')?.focus());

  // Access tokens expire: ask Nextcloud for a new one a few minutes ahead.
  handlers.set('Reset_Access_Token', (values) => {
    const token = String(values.token ?? '');
    const ttl = Number(values.token_ttl ?? 0);
    if (token) void fetch(api('token'), { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ token, ttl }) });
  });
  if (cfg.tokenTtl) {
    const wait = cfg.tokenTtl - Date.now() - 5 * 60_000;
    if (wait > 0 && wait < 2 ** 31) setTimeout(() => post('App_TokenExpiring'), wait);
  }

  // What the shim has to say: reloads, conflicts, save results.
  const events = new EventSource(api('events'));
  events.addEventListener('reload', reopen);
  events.addEventListener('conflict', showConflict);
  events.addEventListener('conflict-resolved', hideBanner);
  events.addEventListener('saved', (e) => {
    persistedRev = Math.max(persistedRev, (JSON.parse((e as MessageEvent).data) as { rev: number }).rev);
    if (currentRev <= persistedRev) say('Saved');
  });
  events.addEventListener('save-failed', (e) => showBanner((JSON.parse((e as MessageEvent).data) as { message: string }).message));
  events.addEventListener('token-expired', () => post('App_TokenExpired'));
  events.addEventListener('notice', (e) => showBanner((JSON.parse((e as MessageEvent).data) as { message: string }).message));

  // For tests and the page's own diagnostics.
  (window as unknown as { wordcraftWopi: unknown }).wordcraftWopi = { editor, saveNow, state: () => ({ currentRev, persistedRev, loaded, blockedLinks }) };
}

/** The suite's project pages: Help › Community, About. */
const PROJECT_PAGES = /^https:\/\/github\.com\/hossamtahahussein\//i;

/** Replace window.open in the editor's frame, and again each time the frame loads a page. */
function guardLinks(frame: HTMLIFrameElement | null, onBlocked: (url: string) => void): void {
  if (!frame) return;
  const patch = () => {
    let win: (Window & { __wcLinks?: boolean }) | null;
    try {
      win = frame.contentWindow as (Window & { __wcLinks?: boolean }) | null;
      if (!win || win.__wcLinks) return;
    } catch {
      return; // not (yet) on this origin
    }
    const open = win.open.bind(win);
    win.__wcLinks = true;
    win.open = ((url?: string | URL) => {
      let target: URL | null = null;
      try {
        target = new URL(String(url ?? ''), win.location.href);
      } catch {}
      if (!target || !['http:', 'https:', 'mailto:'].includes(target.protocol) || PROJECT_PAGES.test(target.href)) {
        onBlocked(String(url));
        return null;
      }
      open(target.href, '_blank', 'noopener,noreferrer');
      return null;
    }) as typeof win.open;
  };
  frame.addEventListener('load', patch);
  patch();
}
