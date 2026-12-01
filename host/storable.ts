// What the host page uploads for a save the editor handed over.
//
// "Save my copy" (the editors offer it when co-editing goes offline, for edits the room never got)
// must become a new file beside this one. Craft Docs marks it as a Save As; Craft Sheets 2.0.0 hands
// it over unmarked, named "<name> (my copy).xlsx" (gridcraft-web's SaveMyCopy). Unmarked, it would
// be a save over the shared file, or be dropped as an older revision.

import type { Upload } from './save-gate.js';

export function storable(file: Upload, opts: { baseFileName: string }): Upload {
  if (!file.saveAs && file.name !== opts.baseFileName && / \(my copy\)\.[^.]+$/i.test(file.name)) return { ...file, saveAs: true };
  return file;
}
