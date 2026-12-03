// Helpers for the compose suite: real Nextcloud 35 + richdocuments 12.0.2, with BACKEND=collabora
// (the baseline) or BACKEND=wordcraft (the shim). The same tests run against both.
import { expect, type Browser, type Page } from '@playwright/test';
import { documentText, editorCall, makeDocx, makeOdp, makePptx, makeXlsx, typeIntoCell, typeIntoCellChecked } from '../e2e-fake/helpers.js';

// The compose stack by default. NC_URL, OFFICE_URL and NC_PASSWORD point the same suite at another
// Nextcloud (a restore drill, say) that has compose/test-accounts.sh's accounts and Workshop share.
export const NC = process.env.NC_URL ?? 'http://nextcloud.localhost:8080';
export const OFFICE = process.env.OFFICE_URL ?? 'http://office.localhost:8080';
export const PASSWORD = process.env.NC_PASSWORD ?? 'wordcraft-e2e-only';
export const BACKEND = (process.env.BACKEND ?? 'wordcraft') as 'wordcraft' | 'collabora';
export { documentText, editorCall, makeDocx, makeOdp, makePptx, makeXlsx, typeIntoCell, expect };

export const auth = (user: string) => `Basic ${Buffer.from(`${user}:${PASSWORD}`).toString('base64')}`;

/** Upload `bytes` as /Workshop/<name> of the owner's files; returns the Nextcloud file id. */
export async function uploadToWorkshop(name: string, bytes: Buffer): Promise<string> {
  const url = `${NC}/remote.php/dav/files/owner/Workshop/${encodeURIComponent(name)}`;
  const put = await fetch(url, { method: 'PUT', headers: { Authorization: auth('owner') }, body: new Uint8Array(bytes) });
  expect(put.status, `upload ${name}`).toBeLessThan(300);
  const find = await fetch(url, {
    method: 'PROPFIND',
    headers: { Authorization: auth('owner'), Depth: '0', 'Content-Type': 'application/xml' },
    body: '<?xml version="1.0"?><d:propfind xmlns:d="DAV:" xmlns:oc="http://owncloud.org/ns"><d:prop><oc:fileid/></d:prop></d:propfind>',
  });
  const id = /<oc:fileid>(\d+)<\/oc:fileid>/.exec(await find.text())?.[1];
  if (!id) throw new Error(`no file id for ${name}`);
  return id;
}

/** Open the file again in a fresh session and, on the shim (whose editor API the test can read),
 * check it shows `marker`. */
export async function reopenShows(browser: Browser, fileId: string, marker: string): Promise<void> {
  const page = await signedIn(browser, 'owner');
  await openInOffice(page, fileId);
  if (BACKEND === 'wordcraft') expect(await editorCall<string>(page, 'getText')).toContain(marker);
  await page.close();
}

/** Make /Workshop/<name> the way the Files app's New menu does (richdocuments fills it with its blank
 * template of that type); returns the Nextcloud file id. */
export async function newFromTemplate(name: string): Promise<string> {
  const res = await fetch(`${NC}/ocs/v2.php/apps/files/api/v1/templates/create?format=json`, {
    method: 'POST',
    headers: { Authorization: auth('owner'), 'OCS-APIRequest': 'true', 'Content-Type': 'application/json' },
    body: JSON.stringify({ filePath: `/Workshop/${name}`, templatePath: '', templateType: 'user' }),
  });
  expect(res.status, await res.clone().text()).toBe(200);
  return String(((await res.json()) as { ocs: { data: { fileid: number } } }).ocs.data.fileid);
}

/** The file's bytes and text as Nextcloud has them now. */
export async function workshopFile(name: string): Promise<{ bytes: Buffer; text: string; etag: string }> {
  const res = await fetch(`${NC}/remote.php/dav/files/owner/Workshop/${encodeURIComponent(name)}`, { headers: { Authorization: auth('owner') } });
  const bytes = Buffer.from(await res.arrayBuffer());
  return { bytes, text: await documentText(bytes).catch(() => ''), etag: res.headers.get('etag') ?? '' };
}

/** Replace the file through WebDAV, as a desktop client would. */
export async function replaceWorkshopFile(name: string, bytes: Buffer): Promise<void> {
  const put = await fetch(`${NC}/remote.php/dav/files/owner/Workshop/${encodeURIComponent(name)}`, { method: 'PUT', headers: { Authorization: auth('owner') }, body: new Uint8Array(bytes) });
  expect(put.status).toBeLessThan(300);
}

/** A signed-in page for `user`, recording every richdocuments postMessage the top window hears. */
export async function signedIn(browser: Browser, user: string): Promise<Page> {
  const context = await browser.newContext({ viewport: { width: 1280, height: 860 } });
  await context.addInitScript(() => {
    if (window.top !== window) return;
    (window as unknown as { __nc: unknown[] }).__nc = [];
    window.addEventListener('message', (e) => {
      try {
        const m = typeof e.data === 'string' ? JSON.parse(e.data) : e.data;
        if (m && m.MessageId) (window as unknown as { __nc: unknown[] }).__nc.push(m);
      } catch {}
    });
  });
  const page = await context.newPage();
  page.on('pageerror', (e) => console.error(`[${user}] page error:`, e.message));
  await page.goto(`${NC}/login`);
  await page.locator('#user').fill(user);
  await page.locator('#password').fill(PASSWORD);
  await page.locator('#password').press('Enter');
  await page.waitForURL((url) => !url.pathname.startsWith('/login'), { timeout: 60_000 });
  return page;
}

/** Open a Workshop file in Nextcloud Office and wait until the office frame says it loaded. */
export async function openInOffice(page: Page, fileId: string): Promise<void> {
  await page.goto(`${NC}/apps/files/files/${fileId}?dir=/Workshop&openfile=true`);
  // Generous: several browsers rendering in software on a CI runner share four cores.
  await page.locator('iframe.office-viewer__iframe').waitFor({ timeout: 240_000 });
  await page.waitForFunction(
    () => (window as unknown as { __nc: Array<{ MessageId: string; Values?: { Status?: string } }> }).__nc.some((m) => m.MessageId === 'App_LoadingStatus' && m.Values?.Status === 'Document_Loaded'),
    undefined,
    { timeout: 240_000 },
  );
  await expect(page.locator('.office-viewer__loading-overlay')).toBeHidden({ timeout: 30_000 });
}

/** Click into the document and move to its end. */
export async function focusDocument(page: Page): Promise<void> {
  await page.waitForTimeout(BACKEND === 'collabora' ? 4000 : 1500);
  const box = (await page.locator('iframe.office-viewer__iframe').boundingBox())!;
  // Dismiss anything a first open shows over the document (Collabora's "what's new" slides).
  await page.keyboard.press('Escape');
  // Low on the page: below a short document's content, so the click places a caret instead of
  // selecting a picture or table under the pointer.
  await page.mouse.click(box.x + box.width / 2, box.y + box.height * 0.8);
  await page.keyboard.press('Control+End');
}

/** Select an empty cell of the open workbook, `rowsBelow` rows under its last used cell: the same
 * keys in Collabora Calc and Craft Sheets. */
export async function goToEmptyCell(page: Page, rowsBelow = 2): Promise<void> {
  await focusDocument(page);
  for (let i = 0; i < rowsBelow; i++) await page.keyboard.press('ArrowDown');
}

/** goToEmptyCell, then type `text`. On WordCraft the typing is checked through the editor's API
 * and repeated if Craft Sheets lost keystrokes, unless `checked` is false (a viewer's typing). */
export async function typeInEmptyCell(page: Page, text: string, { checked = true } = {}): Promise<void> {
  await goToEmptyCell(page);
  await (checked && BACKEND === 'wordcraft' ? typeIntoCellChecked(page, text) : typeIntoCell(page, text));
}

/** Add `text` to the open deck's first slide. In WordCraft through the editor's API (typing on
 * Craft Slides' canvas doesn't reach it in the test browser); in Collabora Impress by selecting
 * the slide's first object and typing at the end of its text. */
export async function addTextToSlide(page: Page, text: string): Promise<void> {
  if (BACKEND === 'wordcraft') {
    await editorCall(page, 'run', 'shape.insert', { preset: 'rect', rect: [40, 300, 400, 60], text });
    return;
  }
  await page.waitForTimeout(4000);
  const box = (await page.locator('iframe.office-viewer__iframe').boundingBox())!;
  await page.keyboard.press('Escape');
  await page.mouse.click(box.x + box.width * 0.6, box.y + box.height * 0.85);
  await page.keyboard.press('Escape');
  await page.keyboard.press('Tab'); // select the slide's first object
  await page.keyboard.press('Enter'); // edit its text, the caret at the end
  await page.keyboard.type(` ${text}`, { delay: 30 });
  await page.keyboard.press('Escape');
  await page.keyboard.press('Escape');
}

/** The names in the owner's Workshop folder. */
export async function workshopNames(): Promise<string[]> {
  const res = await fetch(`${NC}/remote.php/dav/files/owner/Workshop/`, { method: 'PROPFIND', headers: { Authorization: auth('owner'), Depth: '1' } });
  return [...(await res.text()).matchAll(/<d:href>[^<]*\/Workshop\/([^<]+)<\/d:href>/g)].map((m) => decodeURIComponent(m[1]!));
}

/** Ask the backend to save now (Collabora autosaves only after 30 s idle). */
export async function saveNow(page: Page): Promise<void> {
  await page.keyboard.press('Control+s');
}

export async function eventually<T>(fn: () => Promise<T>, check: (v: T) => boolean, what: string, timeout = 60_000): Promise<T> {
  const end = Date.now() + timeout;
  for (;;) {
    const v = await fn();
    if (check(v)) return v;
    if (Date.now() > end) throw new Error(`timed out waiting for ${what}; last: ${JSON.stringify(v).slice(0, 300)}`);
    await new Promise((r) => setTimeout(r, 500));
  }
}

export const unique = (prefix: string) => `${prefix}-${Date.now().toString(36)}${Math.random().toString(36).slice(2, 6)}`;
