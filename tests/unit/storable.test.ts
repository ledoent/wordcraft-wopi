import { describe, expect, it } from 'vitest';
import type { Upload } from '../../host/save-gate.js';
import { storable } from '../../host/storable.js';

const save = (name: string, saveAs = false): Upload => ({ bytes: new ArrayBuffer(4), name, saveAs });
const opts = { baseFileName: 'Budget.xlsx' };

describe('storable', () => {
  it('makes Craft Sheets’ unmarked "Save my copy" a new file, as Craft Docs marks it', () => {
    expect(storable(save('Budget (my copy).xlsx'), opts).saveAs).toBe(true);
  });

  it('leaves saves of the file itself alone, even one already named "(my copy)"', () => {
    expect(storable(save('Budget.xlsx'), opts).saveAs).toBe(false);
    expect(storable(save('Budget (my copy).xlsx'), { baseFileName: 'Budget (my copy).xlsx' }).saveAs).toBe(false);
  });

  it('leaves exports and marked copies as they are', () => {
    expect(storable(save('Budget.pdf'), opts)).toEqual(save('Budget.pdf'));
    expect(storable(save('Other.xlsx', true), opts)).toEqual(save('Other.xlsx', true));
  });
});
