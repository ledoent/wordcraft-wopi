// Every mimetype richdocuments may ask discovery about. richdocuments 10.3.2 doesn't take its list
// from discovery: it is hardcoded (lib/Capabilities.php MIMETYPES, MIMETYPES_MSOFFICE,
// MIMETYPES_OPTIONAL and, with secure view, SECURE_VIEW_ADDITIONAL_MIMES), and opening a type that
// discovery lacks fails with HTTP 500 (lib/TokenManager.php getUrlSrc). So discovery answers all of
// them; the ones the editors can't edit get a page that says so (src/pages.ts `unsupported`).
// tests/unit/discovery.test.ts checks this list against the pinned richdocuments source.

import { zipEntries, zipEntry } from './zip.js';

export const RICHDOCUMENTS_MIMETYPES = [
  // MIMETYPES
  'application/vnd.oasis.opendocument.text',
  'application/vnd.oasis.opendocument.spreadsheet',
  'application/vnd.oasis.opendocument.graphics',
  'application/vnd.oasis.opendocument.presentation',
  'application/vnd.oasis.opendocument.text-flat-xml',
  'application/vnd.oasis.opendocument.spreadsheet-flat-xml',
  'application/vnd.oasis.opendocument.graphics-flat-xml',
  'application/vnd.oasis.opendocument.presentation-flat-xml',
  'application/vnd.lotus-wordpro',
  'application/vnd.visio',
  'application/vnd.ms-visio.drawing',
  'application/vnd.wordperfect',
  'application/rtf',
  'application/vnd.oasis.opendocument.text-template',
  'application/vnd.oasis.opendocument.spreadsheet-template',
  'application/vnd.oasis.opendocument.presentation-template',
  'text/rtf',
  'application/x-iwork-pages-sffpages',
  'application/x-iwork-numbers-sffnumbers',
  'application/x-iwork-keynote-sffkey',
  // MIMETYPES_MSOFFICE
  'application/msword',
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  'application/vnd.openxmlformats-officedocument.wordprocessingml.template',
  'application/vnd.ms-word.document.macroEnabled.12',
  'application/vnd.ms-word.template.macroEnabled.12',
  'application/vnd.ms-excel',
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  'application/vnd.openxmlformats-officedocument.spreadsheetml.template',
  'application/vnd.ms-excel.sheet.macroEnabled.12',
  'application/vnd.ms-excel.template.macroEnabled.12',
  'application/vnd.ms-excel.addin.macroEnabled.12',
  'application/vnd.ms-excel.sheet.binary.macroEnabled.12',
  'application/vnd.ms-powerpoint',
  'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  'application/vnd.openxmlformats-officedocument.presentationml.template',
  'application/vnd.openxmlformats-officedocument.presentationml.slideshow',
  'application/vnd.ms-powerpoint.addin.macroEnabled.12',
  'application/vnd.ms-powerpoint.presentation.macroEnabled.12',
  'application/vnd.ms-powerpoint.template.macroEnabled.12',
  'application/vnd.ms-powerpoint.slideshow.macroEnabled.12',
  'text/csv',
  // MIMETYPES_OPTIONAL
  'image/svg+xml',
  'application/pdf',
  'text/plain',
  'text/markdown',
  'text/spreadsheet',
  // SECURE_VIEW_ADDITIONAL_MIMES (only with secure view, which the editor refuses anyway)
  'image/jpeg',
  'image/cgm',
  'image/vnd.dxf',
  'image/x-emf',
  'image/x-wmf',
  'image/x-wpg',
  'image/x-freehand',
  'image/bmp',
  'image/png',
  'image/gif',
  'image/tiff',
  'image/jpg',
] as const;

/** The suite's editors (craft-collab-embed's `app`). */
export type App = 'docs' | 'sheets' | 'slides';
export const APPS: readonly App[] = ['docs', 'sheets', 'slides'];
/** The package formats the shim can tell apart. */
export type Format = 'docx' | 'xlsx' | 'pptx' | 'odt' | 'ods' | 'odp';

/** The formats the shim edits, by mimetype: the file extension and the editor that opens it. Only
 * formats an editor also saves: Craft Sheets opens .ods (values only) and .csv but saves them as
 * .xlsx, so those stay on the unsupported page. */
export const EDITABLE: Record<string, { ext: Format; app: App }> = {
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document': { ext: 'docx', app: 'docs' },
  'application/vnd.oasis.opendocument.text': { ext: 'odt', app: 'docs' },
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': { ext: 'xlsx', app: 'sheets' },
};

/** The extensions the shim edits, with their editor. */
export const EDITABLE_EXTENSIONS: Record<string, App> = Object.fromEntries(Object.values(EDITABLE).map(({ ext, app }) => [ext, app]));

/** Whether the shim edits `mimetype`, given which editors are installed. */
export function isEditable(mimetype: string, apps: ReadonlySet<App>): boolean {
  return Object.hasOwn(EDITABLE, mimetype) && apps.has(EDITABLE[mimetype]!.app);
}

/** The extensions the installed editors edit, as words: ".docx, .odt and .xlsx". */
export function editableList(apps: ReadonlySet<App>): string {
  const exts = Object.entries(EDITABLE_EXTENSIONS)
    .filter(([, app]) => apps.has(app))
    .map(([ext]) => `.${ext}`);
  return exts.length > 1 ? `${exts.slice(0, -1).join(', ')} and ${exts.at(-1)}` : (exts[0] ?? 'no');
}

/** What richdocuments shows for a file the shim doesn't edit. */
export function unsupportedMessage(ext: string, apps: ReadonlySet<App>): string {
  return `WordCraft can't open .${ext || '?'} files yet. It opens ${editableList(apps)} files.`;
}

/** The lower-cased extension of a file name, or ''. */
export function extensionOf(name: string): string {
  const dot = name.lastIndexOf('.');
  return dot > 0 ? name.slice(dot + 1).toLowerCase() : '';
}

/** Each OOXML format's main part and that part's root element. These are the conventional part
 * names, which every producer the shim meets uses (Office, LibreOffice, the Craft editors). */
const OOXML: Record<'docx' | 'xlsx' | 'pptx', [part: string, root: string]> = {
  docx: ['word/document.xml', 'document'],
  xlsx: ['xl/workbook.xml', 'workbook'],
  pptx: ['ppt/presentation.xml', 'presentation'],
};
const ODF: Record<string, 'odt' | 'ods' | 'odp'> = {
  'application/vnd.oasis.opendocument.text': 'odt',
  'application/vnd.oasis.opendocument.spreadsheet': 'ods',
  'application/vnd.oasis.opendocument.presentation': 'odp',
};

/** What `bytes` are: an ODF package by its `mimetype` entry, an OOXML package by its main part, or
 * neither (null): not a zip, another kind of zip (Craft Slides' .deckcraft), or another format. */
export function sniffFormat(bytes: Uint8Array): Format | null {
  const entries = zipEntries(bytes);
  if (!entries) return null;
  const mimetype = entries.has('mimetype') ? zipEntry(bytes, entries, 'mimetype', 1024) : null;
  if (mimetype) {
    const type = new TextDecoder().decode(mimetype).trim();
    if (Object.hasOwn(ODF, type)) return ODF[type]!;
  }
  if (!entries.has('[Content_Types].xml')) return null;
  for (const [format, [part]] of Object.entries(OOXML)) if (entries.has(part)) return format as Format;
  return null;
}

/**
 * Why `bytes` can't be trusted as a .`ext` file, or null if they can. The editors open a damaged
 * package as an empty document without saying so; loaded into a room, that empty document would
 * be autosaved over the real file. So the package must be the format its name says, and its main
 * part must read and close its root element.
 */
export function damage(bytes: Uint8Array, ext: Format): string | null {
  if (sniffFormat(bytes) !== ext) return `it isn't a .${ext} file inside`;
  const [part, root] = ext === 'docx' || ext === 'xlsx' || ext === 'pptx' ? OOXML[ext] : ['content.xml', 'document-content'];
  const entries = zipEntries(bytes)!;
  const xml = zipEntry(bytes, entries, part);
  if (!xml) return `its ${part} can't be read`;
  if (!closesRoot(new TextDecoder().decode(xml), root)) return `its ${part} is cut short or broken`;
  return null;
}

/** Whether XML `text`'s root element is `local` (in any namespace prefix) and is closed. */
function closesRoot(text: string, local: string): boolean {
  // The first tag that isn't a declaration, comment, processing instruction or doctype.
  const m = /<([^?!/\s>][^\s/>]*)[^>]*?(\/?)>/.exec(text);
  if (!m) return false;
  const qname = m[1]!;
  if (qname.slice(qname.indexOf(':') + 1) !== local) return false;
  if (m[2] === '/') return text.slice(m.index + m[0].length).trim() === '';
  return text.trimEnd().endsWith(`</${qname}>`);
}
