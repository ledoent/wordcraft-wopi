// Every mimetype richdocuments may ask discovery about. richdocuments (12.0.2, as 10.3.2 before it)
// doesn't take its list from discovery: it is hardcoded (lib/Capabilities.php MIMETYPES,
// MIMETYPES_MSOFFICE, MIMETYPES_OPTIONAL and, with secure view, SECURE_VIEW_ADDITIONAL_MIMES), and
// opening a type that discovery lacks fails with HTTP 500 (lib/TokenManager.php getUrlSrc). So
// discovery answers all of them; the ones the editors can't edit get a page that says so
// (src/pages.ts `unsupported`). tests/unit/discovery.test.ts checks this list against the pinned
// richdocuments source; scripts/richdocuments-mimetypes.mjs regenerates that fixture for a release.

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
  'application/epub+zip',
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
 * .xlsx, and Craft Slides can't open .odp at all, so those stay on the unsupported page. */
export const EDITABLE: Record<string, { ext: Format; app: App }> = {
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document': { ext: 'docx', app: 'docs' },
  'application/vnd.oasis.opendocument.text': { ext: 'odt', app: 'docs' },
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': { ext: 'xlsx', app: 'sheets' },
  'application/vnd.openxmlformats-officedocument.presentationml.presentation': { ext: 'pptx', app: 'slides' },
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
/** ODF packages by their `mimetype` entry. A template (.ott, .ots, .otp) is the same package as its
 * document under another type, and opens as one. */
const ODF: Record<string, 'odt' | 'ods' | 'odp'> = {
  'application/vnd.oasis.opendocument.text': 'odt',
  'application/vnd.oasis.opendocument.text-template': 'odt',
  'application/vnd.oasis.opendocument.spreadsheet': 'ods',
  'application/vnd.oasis.opendocument.spreadsheet-template': 'ods',
  'application/vnd.oasis.opendocument.presentation': 'odp',
  'application/vnd.oasis.opendocument.presentation-template': 'odp',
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

/** How much inflated XML damage() reads at most; parts past it go unchecked. */
const CHECK_BYTES = 128 * 1024 * 1024;

/**
 * Why `bytes` can't be trusted as a .`ext` file, or null if they can. The editors open a damaged
 * package as an empty document without saying so; loaded into a room, that empty document would
 * be autosaved over the real file. So the package must be the format its name says, and every XML
 * part (the main one first, which must also be the right element) must match its checksum and
 * close its root element.
 */
export function damage(bytes: Uint8Array, ext: Format): string | null {
  if (sniffFormat(bytes) !== ext) return `it isn't a .${ext} file inside`;
  const [main, root] = ext === 'docx' || ext === 'xlsx' || ext === 'pptx' ? OOXML[ext] : ['content.xml', 'document-content'];
  const entries = zipEntries(bytes)!;
  if (!entries.has(main)) return `it has no ${main}`;
  const parts = [main, ...[...entries.keys()].filter((name) => name !== main && /\.(xml|rels)$/i.test(name))];
  let budget = CHECK_BYTES;
  for (const part of parts) {
    const size = entries.get(part)!.size;
    if (size > budget) break;
    budget -= size;
    const xml = zipEntry(bytes, entries, part, size);
    if (!xml) return `its ${part} can't be read`;
    if (!closesRoot(xml, part === main ? root : null)) return `its ${part} is cut short or broken`;
  }
  return null;
}

/** `text` without the whitespace, comments and processing instructions that may follow the root
 * element. */
function withoutTrailingMisc(text: string): string {
  for (;;) {
    text = text.trimEnd();
    const open = text.endsWith('-->') ? text.lastIndexOf('<!--') : text.endsWith('?>') ? text.lastIndexOf('<?') : -1;
    if (open < 0) return text;
    text = text.slice(0, open);
  }
}

/** Whether XML `bytes` close their root element, and that element is `local` (in any namespace
 * prefix) when given. Reads only the head and tail, so big parts cost no more than small ones. */
function closesRoot(bytes: Uint8Array, local: string | null): boolean {
  // OOXML parts may be UTF-16, with a byte order mark.
  const decoder = new TextDecoder(bytes[0] === 0xff && bytes[1] === 0xfe ? 'utf-16le' : bytes[0] === 0xfe && bytes[1] === 0xff ? 'utf-16be' : 'utf-8');
  const head = decoder.decode(bytes.subarray(0, 64 * 1024));
  // The first tag that isn't a declaration, comment, processing instruction or doctype.
  const m = /<([^?!/\s>][^\s/>]*)[^>]*?(\/?)>/.exec(head);
  if (!m) return false;
  const qname = m[1]!;
  if (local !== null && qname.slice(qname.indexOf(':') + 1) !== local) return false;
  if (m[2] === '/') return bytes.length <= 64 * 1024 && withoutTrailingMisc(head.slice(m.index + m[0].length)) === '';
  return withoutTrailingMisc(decoder.decode(bytes.subarray(-4096))).endsWith(`</${qname}>`);
}
