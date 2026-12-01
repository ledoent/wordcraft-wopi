import JSZip from 'jszip';
import { docx, odt, otherZip, pptx, withPart, xlsx } from './fixtures.js';
import { describe, expect, it } from 'vitest';
import { damage, editableList, extensionOf, sniffFormat, unsupportedMessage } from '../../src/mimetypes.js';
import { encodeUtf7 } from '../../src/utf7.js';
import { parseWopiSrc, WopiError } from '../../src/wopi-client.js';
import { zipEntries, zipEntry } from '../../src/zip.js';

const text = (s: string) => new TextEncoder().encode(s);

describe('zip', () => {
  it('lists entries and reads stored and deflated ones, even after a comment', async () => {
    const zip = new JSZip();
    zip.file('a.txt', 'stored', { compression: 'STORE' });
    zip.file('b.txt', 'deflated '.repeat(50), { compression: 'DEFLATE' });
    const bytes = await zip.generateAsync({ type: 'uint8array', comment: 'a zip comment' });
    const entries = zipEntries(bytes)!;
    expect([...entries.keys()]).toEqual(['a.txt', 'b.txt']);
    expect(new TextDecoder().decode(zipEntry(bytes, entries, 'a.txt')!)).toBe('stored');
    expect(new TextDecoder().decode(zipEntry(bytes, entries, 'b.txt')!)).toBe('deflated '.repeat(50));
    expect(zipEntry(bytes, entries, 'missing')).toBeNull();
  });

  it('refuses what isn’t a zip, and entries bigger than allowed', async () => {
    expect(zipEntries(text('PK\u0003\u0004 but nothing else'))).toBeNull();
    expect(zipEntries(new Uint8Array(0))).toBeNull();
    const bytes = await xlsx('x'.repeat(5000));
    expect(zipEntry(bytes, zipEntries(bytes)!, 'xl/worksheets/sheet1.xml', 1000)).toBeNull();
  });
});

describe('sniffFormat', () => {
  it('tells each office format apart by its main part or ODF mimetype', async () => {
    expect(sniffFormat(await docx())).toBe('docx');
    expect(sniffFormat(await xlsx())).toBe('xlsx');
    expect(sniffFormat(await pptx())).toBe('pptx');
    expect(sniffFormat(await odt())).toBe('odt');
    expect(sniffFormat(await odt('spreadsheet'))).toBe('ods');
    expect(sniffFormat(await odt('presentation'))).toBe('odp');
  });

  it('knows nothing else: PDF, text, another kind of zip (a .deckcraft)', async () => {
    expect(sniffFormat(text('%PDF-1.7 …'))).toBeNull();
    expect(sniffFormat(text('just text'))).toBeNull();
    expect(sniffFormat(await otherZip())).toBeNull();
  });

  it('reads extensions case-insensitively', () => {
    expect(extensionOf('Report.DOCX')).toBe('docx');
    expect(extensionOf('.hidden')).toBe('');
    expect(extensionOf('noext')).toBe('');
  });
});

describe('damage', () => {
  it('passes whole packages, including a self-closed ODF root and richdocuments’ empty .pptx', async () => {
    expect(damage(await docx(), 'docx')).toBeNull();
    expect(damage(await xlsx(), 'xlsx')).toBeNull();
    expect(damage(await pptx(), 'pptx')).toBeNull();
    expect(damage(await odt(), 'odt')).toBeNull();
  });

  it('names what is wrong: another format inside, a broken main part, not a zip', async () => {
    expect(damage(await docx(), 'xlsx')).toMatch(/isn't a \.xlsx file/);
    expect(damage(text('not a zip'), 'xlsx')).toMatch(/isn't a \.xlsx file/);
    expect(damage(await withPart(await xlsx(), 'xl/workbook.xml', '<workbook><sheets><sheet name="Cut" r:id="rId1"'), 'xlsx')).toMatch(/cut short or broken/);
    expect(damage(await withPart(await pptx(), 'ppt/presentation.xml', '<p:presentation><p:sldIdLst>'), 'pptx')).toMatch(/cut short or broken/);
    expect(damage(await withPart(await docx(), 'word/document.xml', '<w:body/>'), 'docx')).toMatch(/cut short or broken/);
  });

  it('notices a main part whose compressed data is corrupt', async () => {
    const bytes = await xlsx('y'.repeat(4000));
    const entries = zipEntries(bytes)!;
    const e = entries.get('xl/workbook.xml')!;
    const corrupt = bytes.slice();
    const start = e.localOffset + 30 + 'xl/workbook.xml'.length;
    corrupt.fill(0xff, start, start + Math.min(40, e.compressedSize));
    expect(damage(corrupt, 'xlsx')).toMatch(/can't be read|cut short/);
  });

  it('checks every XML part, not only the main one: the cells of a workbook are in its sheets', async () => {
    const cut = await withPart(await xlsx(), 'xl/worksheets/sheet1.xml', '<worksheet><sheetData><row r="1"><c r="A1"');
    expect(damage(cut, 'xlsx')).toBe('its xl/worksheets/sheet1.xml is cut short or broken');
  });

  it('notices a stored part whose bytes no longer match its checksum', async () => {
    const zip = new JSZip();
    for (const [name, data] of Object.entries((await JSZip.loadAsync(await xlsx('checksum'))).files)) if (!data.dir) zip.file(name, await data.async('uint8array'));
    const bytes = await zip.generateAsync({ type: 'uint8array', compression: 'STORE' });
    const at = new TextDecoder('latin1').decode(bytes).indexOf('checksum');
    bytes[at] = 'C'.charCodeAt(0);
    expect(damage(bytes, 'xlsx')).toBe("its xl/worksheets/sheet1.xml can't be read");
  });

  it('allows what XML allows around the root: a declaration, a byte order mark, UTF-16, trailing comments', async () => {
    expect(damage(await withPart(await docx(), 'word/document.xml', '﻿<?xml version="1.0"?>\n<w:document xmlns:w="w"><w:body/></w:document>\n<!-- written by hand -->\n'), 'docx')).toBeNull();
    const utf16 = new Uint8Array([0xff, 0xfe, ...new Uint8Array(new Uint16Array([...'<Types xmlns="t"></Types>'].map((c) => c.charCodeAt(0))).buffer)]);
    const zip = await JSZip.loadAsync(await docx());
    zip.file('[Content_Types].xml', utf16);
    expect(damage(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }), 'docx')).toBeNull();
  });

  it('takes an ODF template as its document format (a .ott made into a .odt)', async () => {
    expect(sniffFormat(await odt('text-template'))).toBe('odt');
    expect(damage(await odt('text-template'), 'odt')).toBeNull();
  });
});

describe('messages', () => {
  it('lists what the installed editors open', () => {
    expect(editableList(new Set(['docs']))).toBe('.docx and .odt');
    expect(editableList(new Set(['docs', 'sheets']))).toBe('.docx, .odt and .xlsx');
    expect(editableList(new Set(['docs', 'sheets', 'slides']))).toBe('.docx, .odt, .xlsx and .pptx');
    expect(unsupportedMessage('ods', new Set(['docs', 'sheets']))).toBe("WordCraft can't open .ods files yet. It opens .docx, .odt and .xlsx files.");
  });
});

describe('UTF-7 (RFC 2152 examples)', () => {
  it('encodes as the RFC does', () => {
    expect(encodeUtf7('Hi Mom -☺-!')).toBe('Hi Mom -+Jjo--!');
    expect(encodeUtf7('日本語')).toBe('+ZeVnLIqe-');
    expect(encodeUtf7('A+B.docx')).toBe('A+-B.docx');
    expect(encodeUtf7('Résumé.docx')).toBe('R+AOk-sum+AOk-.docx');
  });
});

describe('parseWopiSrc', () => {
  const allowed = ['https://docs.example'];
  it('reads file id, instance and version', () => {
    const s = parseWopiSrc('https://docs.example/index.php/apps/richdocuments/wopi/files/123_oc8z9_4', allowed);
    expect(s).toMatchObject({ fileId: '123', instanceId: 'oc8z9', version: '4', fileKey: 'oc8z9:123', origin: 'https://docs.example' });
    expect(parseWopiSrc('https://docs.example/apps/richdocuments/wopi/files/9_ocx', allowed).version).toBe('0');
  });

  it('refuses hosts outside the allowlist (no requests to arbitrary servers)', () => {
    expect(() => parseWopiSrc('https://evil.example/wopi/files/1_oc', allowed)).toThrow(WopiError);
    expect(() => parseWopiSrc('https://user:pw@docs.example/wopi/files/1_oc', allowed)).toThrow(WopiError);
    expect(() => parseWopiSrc('https://docs.example/somewhere/else', allowed)).toThrow(WopiError);
    expect(() => parseWopiSrc('file:///etc/passwd', allowed)).toThrow(WopiError);
  });

  it('keys rooms on the file, not the host name that reached it', () => {
    const a = parseWopiSrc('https://docs.example/wopi/files/5_oci', ['https://docs.example', 'https://alias.example']);
    const b = parseWopiSrc('https://alias.example/wopi/files/5_oci', ['https://docs.example', 'https://alias.example']);
    expect(a.fileKey).toBe(b.fileKey);
  });
});
