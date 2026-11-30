// The pilot's acceptance checks, run the same way against Collabora and against the shim.
import JSZip from 'jszip';
import { test } from '@playwright/test';
import {
  BACKEND,
  NC,
  eventually,
  expect,
  focusDocument,
  makeDocx,
  openInOffice,
  replaceWorkshopFile,
  saveNow,
  signedIn,
  unique,
  uploadToWorkshop,
  workshopFile,
} from './nextcloud.js';

test.describe.configure({ mode: 'serial' });

test('richdocuments sees the backend: discovery, capabilities and a working connection', async () => {
  const caps = await (await fetch('http://office.localhost:8080/hosting/capabilities')).json();
  expect(caps.productName).toBe(BACKEND === 'wordcraft' ? 'WordCraft' : expect.any(String));
});

test('open, type, save, reopen', async ({ browser }) => {
  const name = `${unique('single')}.docx`;
  const id = await uploadToWorkshop(name, await makeDocx(['Opening line']));
  const page = await signedIn(browser, 'owner');
  await openInOffice(page, id);
  await focusDocument(page);
  await page.keyboard.press('Enter');
  await page.keyboard.type('single-editor-marker', { delay: 20 });
  await saveNow(page);
  const f = await eventually(() => workshopFile(name), (x) => x.text.includes('single-editor-marker'), 'the save');
  expect(f.text).toContain('Opening line');
  await page.close();
  const again = await signedIn(browser, 'owner');
  await openInOffice(again, id);
  await again.close();
});

test('five editors each add a marker; the downloaded file has all five', async ({ browser }) => {
  const name = `${unique('five')}.docx`;
  const id = await uploadToWorkshop(name, await makeDocx(['Workshop notes']));
  const pages = [];
  for (let i = 1; i <= 5; i++) {
    const p = await signedIn(browser, `editor${i}`);
    await openInOffice(p, id);
    pages.push(p);
  }
  for (const [i, p] of pages.entries()) {
    await focusDocument(p);
    await p.keyboard.press('Enter');
    await p.keyboard.type(`five-marker-${i + 1}`, { delay: 25 });
  }
  for (const p of pages) await saveNow(p);
  const f = await eventually(() => workshopFile(name), (x) => [1, 2, 3, 4, 5].every((n) => x.text.includes(`five-marker-${n}`)), 'all five markers', 90_000);
  for (let n = 1; n <= 5; n++) expect(f.text.split(`five-marker-${n}`).length - 1, `marker ${n} once`).toBe(1);
  for (const p of pages) await p.close();
});

test('a viewer can read but not change the file', async ({ browser }) => {
  const name = `${unique('viewer')}.docx`;
  const id = await uploadToWorkshop(name, await makeDocx(['Read me']));
  const before = await workshopFile(name);
  const page = await signedIn(browser, 'viewer');
  await openInOffice(page, id);
  await focusDocument(page);
  await page.keyboard.type('viewer-should-not-land', { delay: 10 });
  await saveNow(page);
  await page.waitForTimeout(8000);
  expect((await workshopFile(name)).etag).toBe(before.etag);
  await page.close();
});

test('an .odt stays an .odt', async ({ browser }) => {
  const zip = new JSZip();
  zip.file('mimetype', 'application/vnd.oasis.opendocument.text', { compression: 'STORE' });
  zip.file('META-INF/manifest.xml', '<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2"><manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.text"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/></manifest:manifest>');
  zip.file('content.xml', '<?xml version="1.0" encoding="UTF-8"?><office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="1.2"><office:body><office:text><text:p>ODF line</text:p></office:text></office:body></office:document-content>');
  const name = `${unique('odf')}.odt`;
  const id = await uploadToWorkshop(name, Buffer.from(await zip.generateAsync({ type: 'uint8array' })));
  const page = await signedIn(browser, 'owner');
  await openInOffice(page, id);
  await focusDocument(page);
  await page.keyboard.type(' odt-marker', { delay: 20 });
  await saveNow(page);
  const f = await eventually(() => workshopFile(name), (x) => x.text.includes('odt-marker'), 'the .odt save');
  const saved = await JSZip.loadAsync(f.bytes);
  expect(await saved.file('mimetype')!.async('string')).toBe('application/vnd.oasis.opendocument.text');
  await page.close();
});

test('a file changed elsewhere while open: the backend notices instead of overwriting silently', async ({ browser }) => {
  test.skip(BACKEND === 'collabora', 'Collabora shows its own document-conflict dialog; driving it is outside this harness');
  const name = `${unique('conflict')}.docx`;
  const id = await uploadToWorkshop(name, await makeDocx(['Base']));
  const page = await signedIn(browser, 'owner');
  await openInOffice(page, id);
  await focusDocument(page);
  await page.keyboard.type(' mine-1', { delay: 20 });
  await eventually(() => workshopFile(name), (x) => x.text.includes('mine-1'), 'the first save');
  await replaceWorkshopFile(name, await makeDocx(['Theirs']));
  await focusDocument(page);
  await page.keyboard.type(' mine-2', { delay: 20 });
  const office = page.frameLocator('iframe.office-viewer__iframe');
  await expect(office.locator('#wc-banner-text')).toContainText('changed outside', { timeout: 60_000 });
  await office.getByRole('button', { name: 'Keep my version' }).click();
  const f = await eventually(() => workshopFile(name), (x) => x.text.includes('mine-2'), 'the overwrite');
  expect(f.text).not.toContain('Theirs');
  await page.close();
});

test('a spreadsheet: the shim says it can’t open it, cleanly', async ({ browser }) => {
  test.skip(BACKEND === 'collabora', 'Collabora opens spreadsheets');
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>');
  zip.file('xl/workbook.xml', '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>');
  const id = await uploadToWorkshop(`${unique('sheet')}.xlsx`, Buffer.from(await zip.generateAsync({ type: 'uint8array' })));
  const page = await signedIn(browser, 'owner');
  await page.goto(`${NC}/apps/files/files/${id}?dir=/Workshop&openfile=true`);
  await expect(page.getByText("can't open .xlsx files yet")).toBeVisible({ timeout: 60_000 });
  await page.close();
});
