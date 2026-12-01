import { describe, expect, it, vi } from 'vitest';
import { SaveGate, type Upload } from '../../host/save-gate.js';
import { storable } from '../../host/storable.js';

const file = (name = 'Plan.docx'): Upload => ({ bytes: new ArrayBuffer(4), name, saveAs: false });
const flush = () => new Promise((r) => setTimeout(r, 0));

describe('SaveGate', () => {
  it('holds Saved until the upload succeeds, and uploads with the Saved revision', async () => {
    let finish!: (ok: boolean) => void;
    const upload = vi.fn((_f: Upload, _rev: number) => new Promise<boolean>((r) => (finish = r)));
    const gate = new SaveGate(upload, () => 1);
    const release = vi.fn();
    void gate.onSave(file());
    gate.onSaved(7, release);
    await flush();
    expect(upload).toHaveBeenCalledWith(expect.anything(), 7);
    expect(release).not.toHaveBeenCalled();
    finish(true);
    await flush();
    expect(release).toHaveBeenCalledOnce();
  });

  it('holds Craft Slides’ Saved while its .deckcraft is converted and the .pptx uploaded', async () => {
    let converted!: (b: ArrayBuffer) => void;
    const uploaded: string[] = [];
    // The host page's upload: convert first (storable), then send.
    const gate = new SaveGate(async (f, _rev) => {
      const out = await storable(f, { baseFileName: 'Deck.pptx', pptx: () => new Promise<ArrayBuffer>((r) => (converted = r)) });
      uploaded.push(out.name);
      return true;
    }, () => 1);
    const release = vi.fn();
    void gate.onSave(file('deck.deckcraft'));
    gate.onSaved(4, release);
    await flush();
    expect(release).not.toHaveBeenCalled();
    converted(new ArrayBuffer(8));
    await flush();
    await flush();
    expect(uploaded).toEqual(['Deck.pptx']);
    expect(release).toHaveBeenCalledOnce();
  });

  it('uploads nothing and holds Saved when Craft Slides can’t export the .pptx', async () => {
    const uploaded: string[] = [];
    const gate = new SaveGate(async (f, _rev) => {
      const out = await storable(f, { baseFileName: 'Deck.pptx', pptx: () => Promise.reject(new Error('call timed out')) });
      uploaded.push(out.name);
      return true;
    }, () => 1);
    const release = vi.fn();
    expect(await Promise.all([gate.onSave(file('deck.deckcraft')), gate.onSaved(4, release)]).then(([ok]) => ok)).toBe(false);
    await flush();
    expect(uploaded).toEqual([]);
    expect(release).not.toHaveBeenCalled();
  });

  it('drops Saved when the upload fails, so the relay asks again', async () => {
    const gate = new SaveGate(async () => false, () => 1);
    const release = vi.fn();
    void gate.onSave(file());
    gate.onSaved(3, release);
    await flush();
    await flush();
    expect(release).not.toHaveBeenCalled();
  });

  it('uploads a save that no Saved follows (Ctrl+S) once the relay has this editor’s edits, with the revision then', async () => {
    vi.useFakeTimers();
    const upload = vi.fn(async () => true);
    let rev = 12;
    let arrived!: () => void;
    const gate = new SaveGate(upload, () => rev, () => new Promise<void>((r) => (arrived = r)));
    void gate.onSave(file());
    await vi.advanceTimersByTimeAsync(200);
    // No Saved came, but the last keystrokes are still on their way to the relay.
    expect(upload).not.toHaveBeenCalled();
    rev = 14;
    arrived();
    await vi.advanceTimersByTimeAsync(0);
    expect(upload).toHaveBeenCalledWith(expect.anything(), 14);
    vi.useRealTimers();
  });

  it('uploads the relay’s own save at its Saved revision, without waiting', async () => {
    const upload = vi.fn(async () => true);
    const gate = new SaveGate(upload, () => 1, () => new Promise<void>(() => {}));
    void gate.onSave(file());
    gate.onSaved(9, () => {});
    await flush();
    expect(upload).toHaveBeenCalledWith(expect.anything(), 9);
  });
});
