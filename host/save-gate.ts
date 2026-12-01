// Holds the editor's `Saved` messages back until the shim confirms the save reached Nextcloud.
//
// The editor (craft-collab-suite apps/wordcraft-web/src/web.rs) answers the relay's Save by
// handing the page the file (`onSave`) and, in the same frame, telling the relay `Saved{rev}`,
// before the page has stored anything. The relay believes it and won't ask again, so a failed
// upload would look saved. The page passes the SDK a WebSocket class whose `send` routes `Saved`
// through this gate: it goes out only once the upload of the bytes it belongs to succeeded.
//
// A save no `Saved` follows is the person's own (Ctrl+S, the File menu, an export). Its bytes hold
// everything the editor shows, including the last keystrokes, which may not have reached the relay
// yet. Stored with the revision the relay has, the file would be ahead of the room; if that page
// then closed, those keystrokes would never reach the room, and the next autosave (from whoever
// opens the file next) would take them back out of Nextcloud. So such a save is uploaded only once
// the editor's own edits have reached the relay, with the revision that includes them.

export interface Upload {
  bytes: ArrayBuffer;
  name: string;
  saveAs: boolean;
}

export type UploadFn = (file: Upload, rev: number) => Promise<boolean>;

/** How long to wait for the `Saved` that follows an autosave before uploading without its rev. */
const SAVED_WAIT_MS = 150;

export class SaveGate {
  /** The newest save handed over and not uploaded yet, waiting to learn its revision. */
  private waiting: { file: Upload; timer: ReturnType<typeof setTimeout>; result: Promise<boolean>; start: (rev: number) => void } | null = null;
  /** The last upload started, and whether it succeeded. */
  private last: Promise<boolean> = Promise.resolve(true);

  constructor(
    private readonly upload: UploadFn,
    /** The editor's current revision (its last collab status). */
    private readonly currentRev: () => number,
    /** Resolves once the relay has this editor's own edits (or after a time limit). */
    private readonly settled: () => Promise<void> = async () => {},
  ) {}

  /** The editor handed over a file (autosave, Ctrl+S, an export). */
  onSave(file: Upload): Promise<boolean> {
    this.flushWaiting();
    let start!: (rev: number) => void;
    const result = new Promise<number>((resolve) => (start = resolve)).then((rev) => this.upload(file, rev));
    const timer = setTimeout(() => this.flushWaiting(), SAVED_WAIT_MS);
    this.waiting = { file, timer, result, start };
    this.last = result.catch(() => false);
    return this.last;
  }

  /** No `Saved` claimed the waiting save: upload it once the relay has this editor's edits, with the
   * revision then. */
  private flushWaiting(): void {
    const w = this.waiting;
    if (!w) return;
    this.waiting = null;
    clearTimeout(w.timer);
    void this.settled().then(() => w.start(this.currentRev()));
  }

  /** The editor sent `Saved{rev}`; `release` sends it to the relay. */
  onSaved(rev: number, release: () => void): void {
    const w = this.waiting;
    if (w) {
      // The Saved that belongs to the save just handed over: now its revision is known.
      this.waiting = null;
      clearTimeout(w.timer);
      w.start(rev);
    }
    void this.last.then((ok) => {
      if (ok) release();
    });
  }
}

/** A WebSocket class for the SDK (`collab.WebSocket`) that sends `Saved` through `gate`. */
export function gatedWebSocket(gate: SaveGate): typeof WebSocket {
  return class GatedWebSocket extends WebSocket {
    override send(data: Parameters<WebSocket['send']>[0]): void {
      if (typeof data === 'string' && data.includes('"Saved"')) {
        try {
          const msg = JSON.parse(data) as { t?: string; rev?: number };
          if (msg.t === 'Saved' && Number.isInteger(msg.rev)) {
            gate.onSaved(msg.rev!, () => {
              if (this.readyState === WebSocket.OPEN) super.send(data);
            });
            return;
          }
        } catch {}
      }
      super.send(data);
    }
  };
}
