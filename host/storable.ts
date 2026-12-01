// What the host page uploads for a save the editor handed over.
//
// - Craft Slides hands back its own .deckcraft format, for Ctrl+S and for co-editing autosaves
//   alike, while the file in Nextcloud is a .pptx: ask the editor for the .pptx instead, and save
//   it as the file itself. deckcraft-web's host bridge has no way to mark a file as a copy
//   (`post_save` sends only a name and bytes), so a .deckcraft is never one.
// - "Save my copy" (the editors offer it when co-editing goes offline, for edits the room never
//   got) must become a new file beside this one. Craft Docs marks it as a Save As; Craft Sheets
//   and Craft Slides 2.0.0 hand it over unmarked, named "<name> (my copy).xlsx" or ".pptx" (their
//   bridges' SaveMyCopy). Unmarked, it would be a save over the shared file, or be dropped as an
//   older revision.

import type { Upload } from './save-gate.js';

export async function storable(file: Upload, opts: { baseFileName: string; pptx: () => Promise<ArrayBuffer> }): Promise<Upload> {
  if (/\.deckcraft$/i.test(file.name)) return { bytes: await opts.pptx(), name: opts.baseFileName, saveAs: false };
  if (!file.saveAs && file.name !== opts.baseFileName && / \(my copy\)\.[^.]+$/i.test(file.name)) return { ...file, saveAs: true };
  return file;
}
