import JSZip from 'jszip';
import { docx, odt } from './fixtures.js';
import { describe, expect, it } from 'vitest';
import { extensionOf, sniffContainer } from '../../src/mimetypes.js';
import { encodeUtf7 } from '../../src/utf7.js';
import { parseWopiSrc, WopiError } from '../../src/wopi-client.js';

describe('sniffContainer', () => {
  it('tells OOXML, ODF and anything else apart', async () => {
    expect(sniffContainer(await docx())).toBe('ooxml');
    expect(sniffContainer(await odt())).toBe('odf');
    expect(sniffContainer(new TextEncoder().encode('%PDF-1.7 …'))).toBeNull();
    const zip = new JSZip();
    zip.file('a.txt', 'x');
    expect(sniffContainer(await zip.generateAsync({ type: 'uint8array' }))).toBeNull();
  });

  it('reads extensions case-insensitively', () => {
    expect(extensionOf('Report.DOCX')).toBe('docx');
    expect(extensionOf('.hidden')).toBe('');
    expect(extensionOf('noext')).toBe('');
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
