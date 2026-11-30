// Every mimetype richdocuments may ask discovery about. richdocuments 10.3.2 doesn't take its list
// from discovery: it is hardcoded (lib/Capabilities.php MIMETYPES, MIMETYPES_MSOFFICE,
// MIMETYPES_OPTIONAL and, with secure view, SECURE_VIEW_ADDITIONAL_MIMES), and opening a type that
// discovery lacks fails with HTTP 500 (lib/TokenManager.php getUrlSrc). So discovery answers all of
// them; the ones WordCraft can't edit get a page that says so (src/pages.ts `unsupported`).
// tests/unit/mimetypes.test.ts checks this list against the pinned richdocuments source.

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

/** The formats the shim edits, by mimetype: the file extension and the container its bytes use. */
export const EDITABLE: Record<string, { ext: string; container: 'ooxml' | 'odf' }> = {
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document': { ext: 'docx', container: 'ooxml' },
  'application/vnd.oasis.opendocument.text': { ext: 'odt', container: 'odf' },
};

/** The extensions the shim edits, with their container. */
export const EDITABLE_EXTENSIONS: Record<string, 'ooxml' | 'odf'> = Object.fromEntries(
  Object.values(EDITABLE).map(({ ext, container }) => [ext, container]),
);

export function isEditable(mimetype: string): boolean {
  return Object.hasOwn(EDITABLE, mimetype);
}

/** The lower-cased extension of a file name, or ''. */
export function extensionOf(name: string): string {
  const dot = name.lastIndexOf('.');
  return dot > 0 ? name.slice(dot + 1).toLowerCase() : '';
}

/** Which container `bytes` are: an ODF package (a zip whose first entry is `mimetype` holding an
 * OpenDocument type), an OOXML package (a zip with `[Content_Types].xml`), or neither. */
export function sniffContainer(bytes: Uint8Array): 'ooxml' | 'odf' | null {
  if (bytes.length < 30 || bytes[0] !== 0x50 || bytes[1] !== 0x4b || bytes[2] !== 0x03 || bytes[3] !== 0x04) return null;
  // ODF puts an uncompressed `mimetype` entry first (ISO/IEC 26300 §17.4).
  const nameLength = bytes[26]! | (bytes[27]! << 8);
  const extraLength = bytes[28]! | (bytes[29]! << 8);
  const firstName = new TextDecoder().decode(bytes.subarray(30, 30 + nameLength));
  if (firstName === 'mimetype') {
    const start = 30 + nameLength + extraLength;
    const head = new TextDecoder().decode(bytes.subarray(start, start + 64));
    if (head.startsWith('application/vnd.oasis.opendocument.')) return 'odf';
  }
  // OOXML: `[Content_Types].xml` is an entry name somewhere in the package (search the bytes; the
  // central directory always holds it).
  const needle = new TextEncoder().encode('[Content_Types].xml');
  outer: for (let i = 0; i + needle.length <= bytes.length; i++) {
    for (let j = 0; j < needle.length; j++) if (bytes[i + j] !== needle[j]) continue outer;
    return 'ooxml';
  }
  return null;
}
