// The pilot's acceptance checks, run the same way against Collabora and against the shim.
import JSZip from 'jszip';
import { test } from '@playwright/test';
import { sniffFormat } from '../../src/mimetypes.js';
import {
  addTextToSlide,
  BACKEND,
  editorCall,
  NC,
  eventually,
  expect,
  focusDocument,
  goToEmptyCell,
  makeDocx,
  makePptx,
  makeXlsx,
  openInOffice,
  replaceWorkshopFile,
  saveNow,
  signedIn,
  typeInEmptyCell,
  typeIntoCell,
  unique,
  uploadToWorkshop,
  workshopFile,
  workshopNames,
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

test('a workbook: type in a cell, save, reopen; it stays an .xlsx', async ({ browser }) => {
  const name = `${unique('book')}.xlsx`;
  const id = await uploadToWorkshop(name, await makeXlsx([['Item', 'Qty'], ['VPS', '1']]));
  const page = await signedIn(browser, 'owner');
  await openInOffice(page, id);
  await typeInEmptyCell(page, 'cellmarker');
  await saveNow(page);
  const f = await eventually(() => workshopFile(name), (x) => x.text.includes('cellmarker'), 'the workbook save');
  expect(sniffFormat(f.bytes)).toBe('xlsx');
  expect(f.text).toContain('A2=VPS');
  await page.close();
  const again = await signedIn(browser, 'owner');
  await openInOffice(again, id);
  await again.close();
});

test('two editors type into different cells of one workbook; the file has both', async ({ browser }) => {
  const name = `${unique('shared-book')}.xlsx`;
  const id = await uploadToWorkshop(name, await makeXlsx([['Who', 'Note']]));
  const [a, b] = [await signedIn(browser, 'editor1'), await signedIn(browser, 'editor2')];
  await openInOffice(a, id);
  await openInOffice(b, id);
  if (BACKEND === 'wordcraft') {
    // Through the API: two software-rendered browsers on a CI runner's four cores lose keystrokes
    // while Craft Sheets opens a cell. The typed path is the single-editor test's.
    await Promise.all([editorCall(a, 'setRange', 'B3', [['alphacell']]), editorCall(b, 'setRange', 'B5', [['bravocell']])]);
  } else {
    // Both pick their cell before either types, so "below the last used cell" means the same row.
    await goToEmptyCell(a, 2);
    await goToEmptyCell(b, 4);
    await Promise.all([typeIntoCell(a, 'alphacell'), typeIntoCell(b, 'bravocell')]);
  }
  await a.waitForTimeout(3000);
  for (const p of [a, b]) await saveNow(p);
  const f = await eventually(() => workshopFile(name), (x) => x.text.includes('alphacell') && x.text.includes('bravocell'), 'both cells', 120_000);
  expect(f.text).toContain('A1=Who');
  for (const p of [a, b]) await p.close();
});

test('a viewer can read a workbook but not change it', async ({ browser }) => {
  const name = `${unique('viewer-book')}.xlsx`;
  const id = await uploadToWorkshop(name, await makeXlsx([['Read', 'me']]));
  const before = await workshopFile(name);
  const page = await signedIn(browser, 'viewer');
  await openInOffice(page, id);
  await typeInEmptyCell(page, 'viewercell', { checked: false });
  await saveNow(page);
  await page.waitForTimeout(8000);
  expect((await workshopFile(name)).etag).toBe(before.etag);
  await page.close();
});

test('New spreadsheet: richdocuments’ empty template opens, takes a cell and saves as .xlsx', async ({ browser }) => {
  const name = `${unique('new-book')}.xlsx`;
  // What the Files app's New menu calls (richdocuments fills the file with its template.xlsx).
  const res = await fetch(`${NC}/ocs/v2.php/apps/files/api/v1/templates/create?format=json`, {
    method: 'POST',
    headers: { Authorization: `Basic ${Buffer.from('owner:wordcraft-e2e-only').toString('base64')}`, 'OCS-APIRequest': 'true', 'Content-Type': 'application/json' },
    body: JSON.stringify({ filePath: `/Workshop/${name}`, templatePath: '', templateType: 'user' }),
  });
  expect(res.status, await res.clone().text()).toBe(200);
  const id = String(((await res.json()) as { ocs: { data: { fileid: number } } }).ocs.data.fileid);
  expect(sniffFormat((await workshopFile(name)).bytes)).toBe('xlsx');
  const page = await signedIn(browser, 'owner');
  await openInOffice(page, id);
  await typeInEmptyCell(page, 'newbookmark');
  await saveNow(page);
  const f = await eventually(() => workshopFile(name), (x) => x.text.includes('newbookmark'), 'the new workbook save');
  expect(sniffFormat(f.bytes)).toBe('xlsx');
  await page.close();
});

test('an .ods: the shim says it can’t open it, cleanly', async ({ browser }) => {
  test.skip(BACKEND === 'collabora', 'Collabora edits .ods');
  const zip = new JSZip();
  zip.file('mimetype', 'application/vnd.oasis.opendocument.spreadsheet', { compression: 'STORE' });
  zip.file('content.xml', '<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"/>');
  const id = await uploadToWorkshop(`${unique('sheet')}.ods`, Buffer.from(await zip.generateAsync({ type: 'uint8array' })));
  const page = await signedIn(browser, 'owner');
  await page.goto(`${NC}/apps/files/files/${id}?dir=/Workshop&openfile=true`);
  await expect(page.getByText("can't open .ods files yet")).toBeVisible({ timeout: 60_000 });
  await page.close();
});

test('a deck: add text, save, reopen; it stays a .pptx, with no .deckcraft beside it', async ({ browser }) => {
  const name = `${unique('deck')}.pptx`;
  const id = await uploadToWorkshop(name, await makePptx(['Quarterly review', 'Goals']));
  const page = await signedIn(browser, 'owner');
  await openInOffice(page, id);
  await addTextToSlide(page, 'slidemarker');
  await saveNow(page);
  const f = await eventually(() => workshopFile(name), (x) => x.text.includes('slidemarker'), 'the deck save');
  expect(sniffFormat(f.bytes)).toBe('pptx');
  expect(f.text).toContain('Goals');
  expect((await workshopNames()).filter((n) => n.endsWith('.deckcraft'))).toEqual([]);
  await page.close();
  const again = await signedIn(browser, 'owner');
  await openInOffice(again, id);
  await again.close();
});

test('two editors add text to one deck; the file has both', async ({ browser }) => {
  test.skip(BACKEND === 'collabora', 'adds through the shim editor’s API');
  const name = `${unique('shared-deck')}.pptx`;
  const id = await uploadToWorkshop(name, await makePptx(['Shared deck']));
  const [a, b] = [await signedIn(browser, 'editor1'), await signedIn(browser, 'editor2')];
  await openInOffice(a, id);
  await openInOffice(b, id);
  await Promise.all([
    editorCall(a, 'run', 'shape.insert', { preset: 'rect', rect: [40, 200, 300, 60], text: 'alphaslide' }),
    editorCall(b, 'run', 'shape.insert', { preset: 'rect', rect: [40, 300, 300, 60], text: 'bravoslide' }),
  ]);
  const f = await eventually(() => workshopFile(name), (x) => x.text.includes('alphaslide') && x.text.includes('bravoslide'), 'both additions', 120_000);
  expect(sniffFormat(f.bytes)).toBe('pptx');
  for (const p of [a, b]) await p.close();
});

test('New presentation: richdocuments’ empty template opens, takes a slide and saves as .pptx', async ({ browser }) => {
  test.skip(BACKEND === 'collabora', 'adds through the shim editor’s API');
  const name = `${unique('new-deck')}.pptx`;
  const res = await fetch(`${NC}/ocs/v2.php/apps/files/api/v1/templates/create?format=json`, {
    method: 'POST',
    headers: { Authorization: `Basic ${Buffer.from('owner:wordcraft-e2e-only').toString('base64')}`, 'OCS-APIRequest': 'true', 'Content-Type': 'application/json' },
    body: JSON.stringify({ filePath: `/Workshop/${name}`, templatePath: '', templateType: 'user' }),
  });
  expect(res.status, await res.clone().text()).toBe(200);
  const id = String(((await res.json()) as { ocs: { data: { fileid: number } } }).ocs.data.fileid);
  const page = await signedIn(browser, 'owner');
  await openInOffice(page, id);
  // The template has no slides at all.
  await editorCall(page, 'run', 'slide.new', { layout: 'title', title: 'newdeckmark' });
  const f = await eventually(() => workshopFile(name), (x) => x.text.includes('newdeckmark'), 'the new deck save');
  expect(sniffFormat(f.bytes)).toBe('pptx');
  await page.close();
});

test('an .odp: the shim says it can’t open it, cleanly', async ({ browser }) => {
  test.skip(BACKEND === 'collabora', 'Collabora edits .odp');
  const zip = new JSZip();
  zip.file('mimetype', 'application/vnd.oasis.opendocument.presentation', { compression: 'STORE' });
  zip.file('content.xml', '<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"/>');
  const id = await uploadToWorkshop(`${unique('talk')}.odp`, Buffer.from(await zip.generateAsync({ type: 'uint8array' })));
  const page = await signedIn(browser, 'owner');
  await page.goto(`${NC}/apps/files/files/${id}?dir=/Workshop&openfile=true`);
  await expect(page.getByText("can't open .odp files yet")).toBeVisible({ timeout: 60_000 });
  await page.close();
});

for (const [kind, name, make] of [
  ['document', 'preview.docx', () => makeDocx(['A page worth a thumbnail'])],
  ['deck', 'preview.pptx', () => makePptx(['A slide worth a thumbnail'])],
] as const) {
  test(`Nextcloud draws a ${kind} thumbnail through the backend's convert-to`, async () => {
    const id = await uploadToWorkshop(`${unique('preview')}-${name}`, await make());
    const res = await eventually(
      () => fetch(`${NC}/index.php/core/preview?fileId=${id}&x=256&y=256&a=1`, { headers: { Authorization: `Basic ${Buffer.from('owner:wordcraft-e2e-only').toString('base64')}` } }),
      (r) => r.status === 200,
      'a preview',
      60_000,
    );
    expect(res.headers.get('content-type')).toMatch(/^image\//);
    expect((await res.arrayBuffer()).byteLength).toBeGreaterThan(500);
  });
}
