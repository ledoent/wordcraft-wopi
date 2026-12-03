import { generateKeyPairSync } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { DOMParser } from '@xmldom/xmldom';
import xpath from 'xpath';
import { describe, expect, it } from 'vitest';
import { APPS, EDITABLE, RICHDOCUMENTS_MIMETYPES, type App } from '../../src/mimetypes.js';
import { capabilities, discoveryXml, hostPage } from '../../src/pages.js';
import { ProofKeys } from '../../src/proof.js';

const rd = JSON.parse(readFileSync(new URL('../fixtures/richdocuments-12.0.2-mimetypes.json', import.meta.url), 'utf8')) as Record<string, string[]>;
const keys = new ProofKeys(generateKeyPairSync('rsa', { modulusLength: 2048 }).privateKey.export({ type: 'pkcs8', format: 'pem' }).toString());
const xml = discoveryXml('https://office.example', keys.discoveryAttributes(), new Set(APPS));
const doc = new DOMParser().parseFromString(xml, 'text/xml');
const XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

/** richdocuments' rule (lib/WOPI/Parser.php): the first action of the app named by the mimetype. */
function urlsrc(mimetype: string, from: typeof doc = doc): string | null {
  const actions = xpath.select(`/wopi-discovery/net-zone/app[@name='${mimetype}']/action`, from as unknown as Node) as Element[];
  return actions[0]?.getAttribute('urlsrc') ?? null;
}

describe('discovery', () => {
  const every = [...rd.MIMETYPES!, ...rd.MIMETYPES_MSOFFICE!, ...rd.MIMETYPES_OPTIONAL!, ...rd.SECURE_VIEW_ADDITIONAL_MIMES!];

  it('answers every mimetype richdocuments 12.0.2 may ask about (else opening it is an HTTP 500)', () => {
    for (const m of every) expect(urlsrc(m), m).not.toBeNull();
    expect(new Set(RICHDOCUMENTS_MIMETYPES)).toEqual(new Set(every));
  });

  it('sends what an editor edits (.docx, .odt, .xlsx, .pptx) to the editor page, everything else to the unsupported page', () => {
    for (const m of every) expect(urlsrc(m), m).toBe(Object.hasOwn(EDITABLE, m) ? 'https://office.example/browser/wc/edit?' : 'https://office.example/browser/wc/unsupported?');
    expect(urlsrc(XLSX)).toBe('https://office.example/browser/wc/edit?');
    expect(urlsrc('application/vnd.openxmlformats-officedocument.presentationml.presentation')).toBe('https://office.example/browser/wc/edit?');
    for (const m of [
      'application/vnd.oasis.opendocument.spreadsheet',
      'text/csv',
      'application/vnd.ms-excel.sheet.macroEnabled.12',
      'application/vnd.ms-excel',
      'application/vnd.oasis.opendocument.presentation',
      'application/vnd.ms-powerpoint',
      'application/vnd.ms-powerpoint.presentation.macroEnabled.12',
      'application/vnd.openxmlformats-officedocument.presentationml.slideshow',
    ]) {
      expect(urlsrc(m), m).toBe('https://office.example/browser/wc/unsupported?');
    }
  });

  it('sends a format to the unsupported page when its editor isn’t installed', () => {
    const docsOnly = new DOMParser().parseFromString(discoveryXml('https://office.example', keys.discoveryAttributes(), new Set<App>(['docs'])), 'text/xml');
    expect(urlsrc(XLSX, docsOnly)).toBe('https://office.example/browser/wc/unsupported?');
    expect(urlsrc('application/vnd.oasis.opendocument.text', docsOnly)).toBe('https://office.example/browser/wc/edit?');
  });

  it('ends each urlsrc in "?" (richdocuments appends WOPISrc=… directly)', () => {
    for (const m of every) expect(urlsrc(m)!.endsWith('?')).toBe(true);
  });

  it('has the Capabilities app and a docx app, which the connection check requires', () => {
    expect(urlsrc('Capabilities')).toBe('https://office.example/hosting/capabilities');
    expect(urlsrc('application/vnd.openxmlformats-officedocument.wordprocessingml.document')).not.toBeNull();
  });

  it('publishes the proof key with current and old attributes', () => {
    const pk = xpath.select1('/wopi-discovery/proof-key', doc as unknown as Node) as Element;
    for (const a of ['value', 'modulus', 'exponent', 'oldvalue', 'oldmodulus', 'oldexponent']) expect(pk.getAttribute(a)).toBeTruthy();
  });

  it('names the zone after the scheme', () => {
    expect(xml).toContain('net-zone name="external-https"');
    expect(discoveryXml('http://office.localhost:8080', keys.discoveryAttributes(), new Set(APPS))).toContain('net-zone name="external-http"');
  });
});

describe('capabilities', () => {
  it('stays below the version that turns on form filling, with conversion off', () => {
    const c = capabilities('0.1.0', 'abc', false);
    expect(c.productVersion).toBe('24.04.0.0');
    expect(c['convert-to']).toEqual({ available: false });
    expect(c.hasWASMSupport).toBe(false);
  });
});

describe('host page', () => {
  it('keeps the config inert: no way out of its script element', () => {
    const html = hostPage({ kind: 'edit', baseFileName: '</script><script>alert(1)</script>.docx', message: '<!--' });
    const config = /<script type="application\/json" id="wc-config">([\s\S]*?)<\/script>/.exec(html)![1]!;
    expect(config).not.toContain('<');
    expect(JSON.parse(config).baseFileName).toBe('</script><script>alert(1)</script>.docx');
    expect(html).not.toContain('<script>alert(1)');
  });
});
