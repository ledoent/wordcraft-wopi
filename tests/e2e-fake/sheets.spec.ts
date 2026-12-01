// Craft Sheets behind the shim: .xlsx opens, edits are saved as .xlsx, viewers can't change
// anything, and a damaged workbook is refused rather than opened empty and saved over.
import JSZip from 'jszip';
import { test, type Page } from '@playwright/test';
import { sniffFormat } from '../../src/mimetypes.js';
import { editorCall, eventually, expect, focusDocument, makeXlsx, openDocument, stored, token, typeIntoCell, typeIntoCellChecked, upload, waitForMessage, wopiLog, NC, OFFICE } from './helpers.js';

/** Type into an empty cell (two rows below the last used one) and commit it: checked through the
 * editor's API (and typed again if keystrokes were lost), unless `checked` is false. */
async function typeInEmptyCell(page: Page, text: string, { checked = true } = {}): Promise<void> {
  await focusDocument(page);
  await page.keyboard.press('ArrowDown');
  await page.keyboard.press('ArrowDown');
  await (checked ? typeIntoCellChecked(page, text) : typeIntoCell(page, text));
}

const posts = async (id: string) => (await wopiLog()).filter((l) => l.path.includes(`/files/${id}_`) && l.method === 'POST');

test('a workbook opens in Craft Sheets, and a typed cell is autosaved as .xlsx', async ({ page }) => {
  const id = await upload('Budget.xlsx', await makeXlsx([['Item', 'Qty'], ['VPS', '1']]));
  await openDocument(page, id, await token(id));
  await typeInEmptyCell(page, 'sheetmark1');
  const after = await eventually(() => stored(id), (f) => f.text.includes('sheetmark1'), 'the autosave', 45_000);
  if (process.env.SHOTS) await page.screenshot({ path: `${process.env.SHOTS}/sheets-autosave.png` });
  expect(sniffFormat(after.bytes)).toBe('xlsx');
  expect(after.text).toContain('A2=VPS');
  // PutFile, with the timestamp check: never PutRelativeFile or a forced save.
  expect((await posts(id)).every((p) => p.override === 'PUT' && p.timestamp)).toBe(true);
});

test('Ctrl+S in Craft Sheets is the page’s: the editor never sees it, and the .xlsx is saved', async ({ page }) => {
  const id = await upload('CtrlS.xlsx', await makeXlsx([['Item', 'Qty']]));
  await openDocument(page, id, await token(id));
  // The page cancels Ctrl+S in the editor's frame before Craft Sheets' own handler can run.
  const editorFrame = page.frames().find((f) => f.url().includes('/browser/wc/editor/sheets/'))!;
  expect(await editorFrame.evaluate(() => !window.dispatchEvent(new KeyboardEvent('keydown', { key: 's', ctrlKey: true, cancelable: true, bubbles: true })))).toBe(true);
  // Autosave would store the edit anyway: hold its uploads back, so only Ctrl+S can.
  await page.route('**/api/session/*/save', (route) => (route.request().headers()['x-save-reason'] === 'autosave' ? route.abort() : route.continue()));
  await typeInEmptyCell(page, 'ctrlsmark');
  await page.waitForTimeout(4000); // past the longest autosave delay
  expect((await stored(id)).text).not.toContain('ctrlsmark');
  await page.keyboard.press('Control+s');
  const after = await eventually(() => stored(id), (f) => f.text.includes('ctrlsmark'), 'the save', 15_000);
  expect(sniffFormat(after.bytes)).toBe('xlsx');
  const saves = await posts(id);
  expect(saves.every((p) => p.override === 'PUT')).toBe(true);
  expect(saves.at(-1)!.autosave).toBe('false');
});

test('two people edit different cells of one workbook; it has both', async ({ browser }) => {
  const id = await upload('Shared.xlsx', await makeXlsx([['Who', 'Note']]));
  const a = await (await browser.newContext()).newPage();
  const b = await (await browser.newContext()).newPage();
  await openDocument(a, id, await token(id, { user: 'ann', name: 'Ann' }));
  await openDocument(b, id, await token(id, { user: 'bob', name: 'Bob' }));
  await Promise.all([editorCall(a, 'setRange', 'B2', [['alpha-cell']]), editorCall(b, 'setRange', 'B3', [['bravo-cell']])]);
  const f = await eventually(() => stored(id), (s) => s.text.includes('alpha-cell') && s.text.includes('bravo-cell'), 'both cells', 45_000);
  expect(f.text).toContain('A1=Who');
  expect(sniffFormat(f.bytes)).toBe('xlsx');
});

test('a viewer can’t change a workbook: what they type reaches neither the file nor the people editing it', async ({ browser }) => {
  const id = await upload('Locked.xlsx', await makeXlsx([['Look', 'only']]));
  const editor = await (await browser.newContext()).newPage();
  await openDocument(editor, id, await token(id, { user: 'ann', name: 'Ann' }));
  const before = await stored(id);
  // The editor has the workbook open, so the viewer joins the room, as a viewer.
  const viewer = await (await browser.newContext()).newPage();
  await openDocument(viewer, id, await token(id, { canWrite: false, user: 'vic', name: 'Vic' }));
  await expect(viewer.frameLocator('iframe[name="office"]').locator('#wc-status')).toHaveText("Read only: changes aren't saved");
  await typeInEmptyCell(viewer, 'viewertyped', { checked: false });
  await viewer.waitForTimeout(5000);
  expect(await editorCall<string>(editor, 'getText')).not.toContain('viewertyped');
  expect((await stored(id)).mtime).toBe(before.mtime);
  expect(await posts(id)).toHaveLength(0);
});

test('a damaged workbook is refused with richdocuments’ error, and the file is left alone', async ({ page }) => {
  const zip = await JSZip.loadAsync(await makeXlsx([['Precious', 'data']]));
  zip.file('xl/workbook.xml', '<workbook><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"');
  const broken = Buffer.from(await zip.generateAsync({ type: 'uint8array' }));
  const id = await upload('Broken.xlsx', broken);
  await page.goto(`${NC}/open.html?file=${id}&token=${await token(id)}&office=${encodeURIComponent(OFFICE)}`);
  const resp = await waitForMessage(page, 'Action_Load_Resp', { success: false });
  expect(String((resp as { Values: { errorMsg: string } }).Values.errorMsg)).toMatch(/damaged/);
  await page.waitForTimeout(3000);
  expect((await stored(id)).bytes.equals(broken)).toBe(true);
  expect(await posts(id)).toHaveLength(0);
});

test('an .ods gets the "not supported yet" message: Craft Sheets would save it as .xlsx', async ({ page }) => {
  const zip = new JSZip();
  zip.file('mimetype', 'application/vnd.oasis.opendocument.spreadsheet', { compression: 'STORE' });
  zip.file('content.xml', '<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"/>');
  const id = await upload('Scores.ods', Buffer.from(await zip.generateAsync({ type: 'uint8array' })));
  await page.goto(`${NC}/open.html?file=${id}&token=${await token(id)}&office=${encodeURIComponent(OFFICE)}`);
  const resp = await waitForMessage(page, 'Action_Load_Resp', { success: false });
  expect(String((resp as { Values: { errorMsg: string } }).Values.errorMsg)).toBe("WordCraft can't open .ods files yet. It opens .docx, .odt and .xlsx files.");
});
