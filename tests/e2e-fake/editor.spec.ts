import { editorCall, eventually, expect, focusDocument, makeDocx, messages, openDocument, stored, token, upload, waitForMessage, wopiLog, NC, OFFICE, test } from './helpers.js';

test('opens like Collabora: Frame_Ready, then Document_Loaded, every WOPI call proof-signed', async ({ page }) => {
  const id = await upload('Plan.docx', await makeDocx(['Hello from the fixture']));
  await openDocument(page, id, await token(id));
  const ids = (await messages(page)).map((m) => m.MessageId);
  expect(ids.indexOf('App_LoadingStatus')).toBe(0);
  const log = (await wopiLog()).filter((l) => l.path.includes(`/files/${id}`));
  expect(log.length).toBeGreaterThanOrEqual(2); // CheckFileInfo + GetFile
  expect(log.every((l) => l.proof === 'valid' && l.status === 200)).toBe(true);
});

test('typing is autosaved to Nextcloud with the timestamp check', async ({ page }) => {
  const id = await upload('Notes.docx', await makeDocx(['First line']));
  await openDocument(page, id, await token(id));
  await focusDocument(page);
  await page.keyboard.press('Enter');
  await page.keyboard.type('Autosaved marker 4711', { delay: 15 });
  const after = await eventually(() => stored(id), (f) => f.text.includes('Autosaved marker 4711'), 'the autosave', 45_000);
  if (process.env.SHOTS) await page.screenshot({ path: `${process.env.SHOTS}/autosave.png` });
  expect(after.text).toContain('First line');
  const puts = (await wopiLog()).filter((l) => l.path.endsWith(`/files/${id}_ocfake/contents`) && l.method === 'POST');
  expect(puts.length).toBeGreaterThan(0);
  expect(puts.every((p) => p.timestamp)).toBe(true);
});

test('✕ saves first, then asks Nextcloud to close', async ({ page }) => {
  const id = await upload('Close.docx', await makeDocx(['Before']));
  await openDocument(page, id, await token(id));
  await focusDocument(page);
  await page.keyboard.type(' typed then closed', { delay: 15 });
  await page.frameLocator('iframe[name="office"]').locator('#wc-close').click();
  await waitForMessage(page, 'UI_Close');
  expect((await stored(id)).text).toContain('typed then closed');
});

test('Ctrl+S then closing at once loses nothing: the next person’s autosave doesn’t take the last words back', async ({ newPage }) => {
  // The editor's Ctrl+S hands over everything it shows, even keystrokes the relay hasn't got yet.
  // Stored before they reach the room, they were lost from it when the tab closed, and the next
  // person's autosave wrote the shorter room over the file (3 runs in 4, before the fix).
  const id = await upload('Quick.docx', await makeDocx(['Opening line']));
  const a = await newPage();
  await openDocument(a, id, await token(id));
  await focusDocument(a);
  await a.keyboard.press('Enter');
  await a.keyboard.type('saved-then-closed-marker', { delay: 20 });
  await a.keyboard.press('Control+s');
  await eventually(() => stored(id), (f) => f.text.includes('saved-then-closed-marker'), 'the save', 30_000).catch(async (e) => {
    const shows = await editorCall<string>(a, 'getText');
    const status = await a.frameLocator('iframe[name="office"]').locator('#wc-status').textContent();
    throw new Error(`${(e as Error).message.slice(0, 80)}… The editor shows ${JSON.stringify(shows)}, status ${JSON.stringify(status)}, file ${JSON.stringify((await stored(id)).text)}`);
  });
  await a.close();
  const b = await newPage();
  // B starts a new room from the file, rather than joining the one A left (which may lack them).
  const loadsFile = b.waitForRequest((r) => /\/api\/session\/[^/]+\/contents$/.test(r.url()), { timeout: 120_000 });
  await openDocument(b, id, await token(id));
  await loadsFile;
  await b.waitForTimeout(5000); // past the longest autosave delay
  expect(await editorCall<string>(b, 'getText')).toContain('saved-then-closed-marker');
  expect((await stored(id)).text).toContain('saved-then-closed-marker');
});

test('two editors type at once; the file has both', async ({ newPage }) => {
  const id = await upload('Together.docx', await makeDocx(['Ann:', 'Bob:']));
  const a = await newPage();
  const b = await newPage();
  await openDocument(a, id, await token(id, { user: 'ann', name: 'Ann' }));
  await openDocument(b, id, await token(id, { user: 'bob', name: 'Bob' }));
  await focusDocument(a);
  await a.keyboard.press('Control+Home');
  await a.keyboard.press('End');
  await focusDocument(b);
  await b.keyboard.press('Control+End');
  await Promise.all([a.keyboard.type(' alpha-marker', { delay: 25 }), b.keyboard.type(' bravo-marker', { delay: 25 })]);
  const f = await eventually(() => stored(id), (s) => s.text.includes('alpha-marker') && s.text.includes('bravo-marker'), 'both markers', 45_000);
  expect(f.text.split('alpha-marker').length - 1).toBe(1);
  expect(f.text.split('bravo-marker').length - 1).toBe(1);
});

test('a viewer opens read only, and nothing is written', async ({ page }) => {
  const id = await upload('ReadOnly.docx', await makeDocx(['Look, do not touch']));
  const before = await stored(id);
  await openDocument(page, id, await token(id, { canWrite: false, user: 'vic', name: 'Vic' }));
  await focusDocument(page);
  await page.keyboard.type('should not land', { delay: 10 });
  await page.waitForTimeout(5000);
  expect((await stored(id)).mtime).toBe(before.mtime);
  expect((await wopiLog()).filter((l) => l.path.includes(`/files/${id}_`) && l.method === 'POST')).toHaveLength(0);
});

test('a hide-download share is refused with richdocuments’ error, not a hang', async ({ page }) => {
  const id = await upload('Secret.docx', await makeDocx(['secret']));
  await page.goto(`${NC}/open.html?file=${id}&token=${await token(id, { hideDownload: true })}&office=${encodeURIComponent(OFFICE)}`);
  const resp = await waitForMessage(page, 'Action_Load_Resp', { success: false });
  expect(String((resp as { Values: { errorMsg: string } }).Values.errorMsg)).toMatch(/download/i);
});

test('a changed-elsewhere file brings up the conflict choice; Keep my version wins', async ({ page }) => {
  const id = await upload('Conflict.docx', await makeDocx(['Base']));
  await openDocument(page, id, await token(id));
  await focusDocument(page);
  await page.keyboard.type(' mine-1', { delay: 15 });
  await eventually(() => stored(id), (s) => s.text.includes('mine-1'), 'the first save', 45_000);
  // Someone saves over it through WebDAV / the desktop client.
  await fetch(`${NC}/test/files/${id}`, { method: 'PUT', body: new Uint8Array(await makeDocx(['Theirs'])) });
  await focusDocument(page);
  await page.keyboard.type(' mine-2', { delay: 15 });
  const office = page.frameLocator('iframe[name="office"]');
  await expect(office.locator('#wc-banner')).toBeVisible({ timeout: 45_000 });
  await expect(office.locator('#wc-banner-text')).toContainText('changed outside');
  await office.getByRole('button', { name: 'Keep my version' }).click();
  const f = await eventually(() => stored(id), (s) => s.text.includes('mine-2'), 'the overwrite', 45_000);
  expect(f.text).not.toContain('Theirs');
});
