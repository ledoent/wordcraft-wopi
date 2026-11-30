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

test('richdocuments sees the backend: discovery, capabilities and a working connection', async () => {
  const caps = await (await fetch('http://office.localhost:8080/hosting/capabilities')).json();
  if (BACKEND === 'wordcraft') expect(caps.productName).toBe('WordCraft');
  else expect(caps.productName).toMatch(/Collabora/);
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

test('five editors type at the same time, each on their own line; the downloaded file has all five', async ({ browser }) => {
  // One prepared line per person, as people co-editing work in different places. Markers are
  // lowercase letters and digits so AutoCorrect leaves them alone.
  const name = `${unique('five')}.docx`;
  const id = await uploadToWorkshop(name, await makeDocx(['Workshop notes', 'Editor 1:', 'Editor 2:', 'Editor 3:', 'Editor 4:', 'Editor 5:']));
  const pages = [];
  for (let i = 1; i <= 5; i++) {
    const p = await signedIn(browser, `editor${i}`);
    await openInOffice(p, id);
    pages.push(p);
  }
  // Each person's caret to the end of their own line.
  for (const [n, p] of pages.entries()) {
    await focusDocument(p);
    await p.keyboard.press('Control+Home');
    for (let k = 0; k <= n; k++) await p.keyboard.press('ArrowDown');
    await p.keyboard.press('End');
  }
  // Everyone types at once, a character at a time.
  const markers = pages.map((_, n) => ` zq${n + 1}mark`);
  for (let c = 0; c < markers[0]!.length; c++) {
    await Promise.all(pages.map((p, n) => p.keyboard.type(markers[n]![c]!)));
    await pages[0]!.waitForTimeout(40);
  }
  await pages[0]!.waitForTimeout(3000);
  for (const p of pages) await saveNow(p);
  const f = await eventually(() => workshopFile(name), (x) => [1, 2, 3, 4, 5].every((n) => x.text.includes(`zq${n}mark`)), 'all five markers', 120_000);
  for (let n = 1; n <= 5; n++) {
    expect(f.text.split(`zq${n}mark`).length - 1, `marker ${n} exactly once`).toBe(1);
    expect(f.text, `marker ${n} on its own line`).toContain(`Editor ${n}: zq${n}mark`);
  }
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

test('Nextcloud draws a thumbnail through the backend\'s convert-to', async () => {
  const name = `${unique('preview')}.docx`;
  const id = await uploadToWorkshop(name, await makeDocx(['A page worth a thumbnail']));
  const res = await eventually(
    () => fetch(`${NC}/index.php/core/preview?fileId=${id}&x=256&y=256&a=1`, { headers: { Authorization: `Basic ${Buffer.from('owner:wordcraft-e2e-only').toString('base64')}` } }),
    (r) => r.status === 200,
    'a preview',
    60_000,
  );
  expect(res.headers.get('content-type')).toMatch(/^image\//);
  expect((await res.arrayBuffer()).byteLength).toBeGreaterThan(500);
});
