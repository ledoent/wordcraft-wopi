// host/storable.ts: what the host uploads for a save the editor handed over.
import { describe, expect, it } from 'vitest';
import type { Upload } from '../../host/save-gate.js';
import { storable } from '../../host/storable.js';

const bytes = (s: string) => new TextEncoder().encode(s).buffer;
const pptx = async () => bytes('pptx bytes');
const save = (name: string, saveAs = false): Upload => ({ bytes: new ArrayBuffer(4), name, saveAs });
const opts = { baseFileName: 'Budget.xlsx', pptx };

describe('storable', () => {
  it('turns a .deckcraft save (Ctrl+S or autosave) into the file’s own .pptx', async () => {
    const out = await storable({ name: 'deck.deckcraft', bytes: bytes('deckcraft'), saveAs: false }, { baseFileName: 'Quarterly Review.pptx', pptx });
    expect(out.name).toBe('Quarterly Review.pptx');
    expect(new TextDecoder().decode(out.bytes)).toBe('pptx bytes');
    expect(out.saveAs).toBe(false);
  });

  it('keeps a copy’s own name, as a .pptx', async () => {
    const out = await storable({ name: 'deck (my copy).deckcraft', bytes: bytes('deckcraft'), saveAs: true }, { baseFileName: 'deck.pptx', pptx });
    expect([out.name, out.saveAs]).toEqual(['deck (my copy).pptx', true]);
  });

  it('makes Craft Sheets’ unmarked "Save my copy" a new file, as Craft Docs marks it', async () => {
    expect((await storable(save('Budget (my copy).xlsx'), opts)).saveAs).toBe(true);
  });

  it('leaves saves of the file itself alone, even one already named "(my copy)"', async () => {
    expect((await storable(save('Budget.xlsx'), opts)).saveAs).toBe(false);
    expect((await storable(save('Budget (my copy).xlsx'), { ...opts, baseFileName: 'Budget (my copy).xlsx' })).saveAs).toBe(false);
  });

  it('passes every other save through without asking the editor', async () => {
    let asked = false;
    const ask = async () => ((asked = true), bytes(''));
    const file = save('Budget.xlsx');
    expect(await storable(file, { baseFileName: 'Budget.xlsx', pptx: ask })).toBe(file);
    expect(await storable(save('Budget.pdf'), { ...opts, pptx: ask })).toEqual(save('Budget.pdf'));
    expect(await storable(save('Other.xlsx', true), { ...opts, pptx: ask })).toEqual(save('Other.xlsx', true));
    expect(asked).toBe(false);
  });
});
