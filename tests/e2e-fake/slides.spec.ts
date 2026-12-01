// Craft Slides behind the shim: .pptx opens, and every save reaches Nextcloud as a .pptx, never as
// the editor's own .deckcraft (which it hands back for Ctrl+S and autosave alike).
import JSZip from 'jszip';
import { test, type Page } from '@playwright/test';
import { sniffFormat } from '../../src/mimetypes.js';
import { editorCall, eventually, expect, makePptx, openDocument, stored, token, upload, waitForMessage, wopiLog, NC, OFFICE } from './helpers.js';

const posts = async (id: string) => (await wopiLog()).filter((l) => l.path.includes(`/files/${id}_`) && l.method === 'POST');
/** A text shape on the current slide, through the editor's API (typing on the canvas doesn't reach it in the test browser). */
const addText = (page: Page, text: string) => editorCall(page, 'run', 'shape.insert', { preset: 'rect', rect: [40, 300, 400, 60], text });

/** Downloads the page starts: a save that went astray would be one. */
function downloads(page: Page): string[] {
  const names: string[] = [];
  page.on('download', (d) => names.push(d.suggestedFilename()));
  return names;
}

test('a deck opens in Craft Slides; an edit is autosaved as .pptx, never as .deckcraft', async ({ page }) => {
  const id = await upload('Review.pptx', await makePptx(['Quarterly review', 'Goals']));
  const got = downloads(page);
  await openDocument(page, id, await token(id));
  await addText(page, 'slidemark1');
  const after = await eventually(() => stored(id), (f) => f.text.includes('slidemark1'), 'the autosave', 45_000);
  if (process.env.SHOTS) await page.screenshot({ path: `${process.env.SHOTS}/slides-autosave.png` });
  expect(sniffFormat(after.bytes)).toBe('pptx');
  expect(after.text).toContain('Quarterly review');
  expect((await posts(id)).every((p) => p.override === 'PUT' && p.timestamp)).toBe(true);
  expect(got).toEqual([]);
});

test('Ctrl+S in Craft Slides stores the .pptx too', async ({ page }) => {
  const id = await upload('Saved.pptx', await makePptx(['Press save']));
  const got = downloads(page);
  await openDocument(page, id, await token(id));
  const before = (await posts(id)).length;
  const box = (await page.locator('iframe').boundingBox())!;
  await page.mouse.click(box.x + box.width / 2, box.y + box.height * 0.5);
  await page.keyboard.press('Control+s');
  await eventually(() => posts(id), (p) => p.length > before, 'the save', 30_000);
  expect(sniffFormat((await stored(id)).bytes)).toBe('pptx');
  expect(got).toEqual([]);
});

test('a viewer can’t change a deck: Craft Slides refuses, and nothing reaches the file or the people editing it', async ({ browser }) => {
  const id = await upload('Locked.pptx', await makePptx(['Look only']));
  const editor = await (await browser.newContext()).newPage();
  await openDocument(editor, id, await token(id, { user: 'ann', name: 'Ann' }));
  const before = await stored(id);
  const viewer = await (await browser.newContext()).newPage();
  await openDocument(viewer, id, await token(id, { canWrite: false, user: 'vic', name: 'Vic' }));
  await expect(viewer.frameLocator('iframe[name="office"]').locator('#wc-status')).toHaveText("Read only: changes aren't saved");
  // Joined as a viewer, Craft Slides itself refuses the edit; nothing must change either way.
  await expect(addText(viewer, 'viewerslide')).rejects.toThrow(/read only/);
  await viewer.waitForTimeout(5000);
  expect(await editorCall<string>(editor, 'getText')).not.toContain('viewerslide');
  expect((await stored(id)).mtime).toBe(before.mtime);
  expect(await posts(id)).toHaveLength(0);
});

test('New presentation: richdocuments’ empty template opens, takes a slide and saves as .pptx', async ({ page }) => {
  // richdocuments 10.3.2 emptyTemplates/template.pptx: a presentation part and nothing else.
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/></Types>');
  zip.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>');
  zip.file('ppt/presentation.xml', '<p:presentation xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">\n <p:notesSz cx="6858000" cy="9144000"/>\n</p:presentation>');
  const id = await upload('New presentation.pptx', Buffer.from(await zip.generateAsync({ type: 'uint8array' })));
  await openDocument(page, id, await token(id));
  await editorCall(page, 'run', 'slide.new', { layout: 'title', title: 'firstslidemark' });
  const after = await eventually(() => stored(id), (f) => f.text.includes('firstslidemark'), 'the first save', 45_000);
  expect(sniffFormat(after.bytes)).toBe('pptx');
});

test('a damaged deck is refused with richdocuments’ error, and the file is left alone', async ({ page }) => {
  const zip = await JSZip.loadAsync(await makePptx(['Precious']));
  zip.file('ppt/presentation.xml', '<p:presentation><p:sldIdLst><p:sldId id="256"');
  const broken = Buffer.from(await zip.generateAsync({ type: 'uint8array' }));
  const id = await upload('Broken.pptx', broken);
  await page.goto(`${NC}/open.html?file=${id}&token=${await token(id)}&office=${encodeURIComponent(OFFICE)}`);
  const resp = await waitForMessage(page, 'Action_Load_Resp', { success: false });
  expect(String((resp as { Values: { errorMsg: string } }).Values.errorMsg)).toMatch(/damaged/);
  await page.waitForTimeout(3000);
  expect((await stored(id)).bytes.equals(broken)).toBe(true);
  expect(await posts(id)).toHaveLength(0);
});

test('an .odp gets the "not supported yet" message: Craft Slides can’t open it', async ({ page }) => {
  const zip = new JSZip();
  zip.file('mimetype', 'application/vnd.oasis.opendocument.presentation', { compression: 'STORE' });
  zip.file('content.xml', '<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"/>');
  const id = await upload('Talk.odp', Buffer.from(await zip.generateAsync({ type: 'uint8array' })));
  await page.goto(`${NC}/open.html?file=${id}&token=${await token(id)}&office=${encodeURIComponent(OFFICE)}`);
  const resp = await waitForMessage(page, 'Action_Load_Resp', { success: false });
  expect(String((resp as { Values: { errorMsg: string } }).Values.errorMsg)).toBe("WordCraft can't open .odp files yet. It opens .docx, .odt, .xlsx and .pptx files.");
});
