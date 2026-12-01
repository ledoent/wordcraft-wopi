import JSZip from 'jszip';

const CONTENT_TYPES = '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>';

/** A minimal .docx: an OOXML package with one paragraph. */
export async function docx(text = 'hello'): Promise<Uint8Array> {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', CONTENT_TYPES);
  zip.file('word/document.xml', `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:body></w:document>`);
  return zip.generateAsync({ type: 'uint8array' });
}

/** A minimal .odt: an ODF package with its stored mimetype first. */
export async function odt(type = 'text'): Promise<Uint8Array> {
  const zip = new JSZip();
  zip.file('mimetype', `application/vnd.oasis.opendocument.${type}`, { compression: 'STORE' });
  zip.file('content.xml', '<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"/>');
  return zip.generateAsync({ type: 'uint8array', mimeType: `application/vnd.oasis.opendocument.${type}` });
}

/** A minimal .xlsx: a workbook with one sheet holding `text` in A1. */
export async function xlsx(text = 'hello'): Promise<Uint8Array> {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', CONTENT_TYPES);
  zip.file('xl/workbook.xml', '<?xml version="1.0" encoding="UTF-8"?>\n<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>\n');
  zip.file('xl/worksheets/sheet1.xml', `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>${text}</t></is></c></row></sheetData></worksheet>`);
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

/** A .pptx shaped like richdocuments' empty template: a presentation part and nothing else. */
export async function pptx(): Promise<Uint8Array> {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', CONTENT_TYPES);
  zip.file('ppt/presentation.xml', '<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">\n <p:notesSz cx="6858000" cy="9144000"/>\n</p:presentation>\n');
  return zip.generateAsync({ type: 'uint8array' });
}

/** `bytes` with zip entry `part` replaced by `content` (to break a package on purpose). */
export async function withPart(bytes: Uint8Array, part: string, content: string): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes);
  zip.file(part, content);
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

/** A zip that is no office package: Craft Slides' own .deckcraft files are like this. */
export async function otherZip(): Promise<Uint8Array> {
  const zip = new JSZip();
  zip.file('deck.json', '{"slides":[]}');
  return zip.generateAsync({ type: 'uint8array' });
}
