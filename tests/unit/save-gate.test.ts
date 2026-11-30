import { describe, expect, it, vi } from 'vitest';
import { SaveGate, type Upload } from '../../host/save-gate.js';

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

  it('drops Saved when the upload fails, so the relay asks again', async () => {
    const gate = new SaveGate(async () => false, () => 1);
    const release = vi.fn();
    void gate.onSave(file());
    gate.onSaved(3, release);
    await flush();
    await flush();
    expect(release).not.toHaveBeenCalled();
  });

  it('uploads a save that no Saved follows (Ctrl+S) with the current revision', async () => {
    vi.useFakeTimers();
    const upload = vi.fn(async () => true);
    const gate = new SaveGate(upload, () => 12);
    void gate.onSave(file());
    expect(upload).not.toHaveBeenCalled();
    await vi.advanceTimersByTimeAsync(200);
    expect(upload).toHaveBeenCalledWith(expect.anything(), 12);
    vi.useRealTimers();
  });
});
