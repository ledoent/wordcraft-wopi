// What the host page uploads for a save the editor handed over.
//
// - Craft Slides hands back its own .deckcraft format, for Ctrl+S and for co-editing autosaves
//   alike (deckcraft-web's host bridge), while the file in Nextcloud is a .pptx: ask the editor for
//   the .pptx instead.
// - "Save my copy" (the editors offer it when co-editing goes offline, for edits the room never
//   got) must become a new file beside this one. Craft Docs marks it as a Save As; Craft Sheets
//   2.0.0 hands it over unmarked, named "<name> (my copy).xlsx" (gridcraft-web's SaveMyCopy).
//   Unmarked, it would be a save over the shared file, or be dropped as an older revision.

import type { Upload } from './save-gate.js';

export async function storable(file: Upload, opts: { baseFileName: string; pptx: () => Promise<ArrayBuffer> }): Promise<Upload> {
  if (/\.deckcraft$/i.test(file.name)) {
    const bytes = await opts.pptx();
    // A save goes to the file itself; a "save a copy" keeps its own name, as a .pptx.
    const name = file.saveAs ? file.name.replace(/\.deckcraft$/i, '.pptx') : opts.baseFileName;
    return { bytes, name, saveAs: file.saveAs };
  }
  if (!file.saveAs && file.name !== opts.baseFileName && / \(my copy\)\.[^.]+$/i.test(file.name)) return { ...file, saveAs: true };
  return file;
}
