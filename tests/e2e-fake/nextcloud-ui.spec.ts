// What the page offers of Nextcloud itself (its sharing and versions sidebars), and what it does
// with the links the editor opens.
import type { Frame, Page } from '@playwright/test';
import { expect, makeDocx, openDocument, test, token, upload, waitForMessage } from './helpers.js';

const bar = (page: Page) => page.frameLocator('iframe[name="office"]');
/** The editor's own frame (Craft Docs), inside the shim's page. */
const editorFrame = (page: Page): Frame => {
  const f = page.frames().find((x) => x.url().includes('/browser/wc/editor/'));
  if (!f) throw new Error('no editor frame');
  return f;
};
const blockedLinks = async (page: Page) =>
  (await page.frames().find((f) => f.url().includes('/browser/wc/') && !f.url().includes('/editor/'))!.evaluate(
    () => (window as unknown as { wordcraftWopi: { state: () => { blockedLinks: number } } }).wordcraftWopi.state().blockedLinks,
  )) as number;

test('Share and Versions open Nextcloud’s own sidebars, as Collabora’s buttons do', async ({ page }) => {
  const id = await upload('Sidebars.docx', await makeDocx(['Share me']));
  await openDocument(page, id, await token(id));
  await bar(page).locator('#wc-share').click();
  await waitForMessage(page, 'UI_Share');
  await bar(page).locator('#wc-versions').click();
  await waitForMessage(page, 'UI_FileVersions');
});

test('a link guest gets neither: richdocuments shares and lists versions only for signed-in people', async ({ page }) => {
  const id = await upload('Guest.docx', await makeDocx(['Shared by link']));
  await openDocument(page, id, await token(id, { anonymous: true, user: '', name: 'Link Guest' }));
  await expect(bar(page).locator('#wc-close')).toBeVisible();
  await expect(bar(page).locator('#wc-share')).toBeHidden();
  await expect(bar(page).locator('#wc-versions')).toBeHidden();
});

test('links the editor opens: web links get a tab that can’t reach back; script links and the suite’s project pages open nothing', async ({ page }) => {
  const id = await upload('Links.docx', await makeDocx(['Links']));
  await openDocument(page, id, await token(id));
  const popups: string[] = [];
  page.context().on('page', (p) => popups.push(p.url()));
  const editor = editorFrame(page);

  for (const url of ['https://github.com/hossamTahaHussein/wordcraft-collab/discussions', 'javascript:alert(document.domain)', 'data:text/html,<script>opener.document.title=1</script>']) {
    expect(await editor.evaluate((u) => window.open(u, '_blank'), url), url).toBeNull();
  }
  await page.waitForTimeout(1000);
  expect(popups).toEqual([]);
  expect(await blockedLinks(page)).toBe(3);
  await expect(bar(page).locator('#wc-status')).toHaveText("That link isn't opened here");

  const opened = page.context().waitForEvent('page');
  await editor.evaluate(() => window.open('http://127.0.0.1:9800/test/log', '_blank'));
  const tab = await opened;
  await tab.waitForLoadState();
  expect(tab.url()).toBe('http://127.0.0.1:9800/test/log');
  expect(await tab.evaluate(() => window.opener)).toBeNull();
  await tab.close();
});

test('Craft Docs’ Help › Community button doesn’t send people to the suite’s GitHub', async ({ browser }) => {
  const context = await browser.newContext({ viewport: { width: 1280, height: 860 } });
  try {
    const page = await context.newPage();
    const id = await upload('Community.docx', await makeDocx(['Community']));
    await openDocument(page, id, await token(id));
    const popups: string[] = [];
    context.on('page', (p) => popups.push(p.url()));
    await page.waitForTimeout(3000);
    // The title bar's Community button, where Craft Docs 2.0.0 draws it at this width.
    await page.mouse.click(1070, 55);
    await expect.poll(() => blockedLinks(page), { timeout: 10_000 }).toBe(1);
    await page.waitForTimeout(1000);
    expect(popups).toEqual([]);
  } finally {
    await context.close();
  }
});
