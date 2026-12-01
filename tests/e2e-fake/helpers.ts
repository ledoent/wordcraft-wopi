import JSZip from 'jszip';
import { test as base, expect, type BrowserContext, type Page } from '@playwright/test';
import { documentText } from '../bench/structure.js';

/** Playwright's test, plus `newPage()`: a page in a browser context of its own (another person),
 * closed when the test ends. A context from `browser.newContext()` otherwise outlives its test, and
 * every editor left open slows the tests after it. */
export const test = base.extend<{ newPage: () => Promise<Page> }>({
  newPage: async ({ browser }, use) => {
    const contexts: BrowserContext[] = [];
    await use(async () => {
      const context = await browser.newContext();
      contexts.push(context);
      return context.newPage();
    });
    await Promise.all(contexts.map((c) => c.close()));
  },
});

export const NC = 'http://127.0.0.1:9800';
export const OFFICE = 'http://localhost:9990';

/** A small .docx with `lines` as paragraphs. */
export async function makeDocx(lines: string[]): Promise<Buffer> {
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
  );
  zip.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  const paras = lines.map((l) => `<w:p><w:r><w:t xml:space="preserve">${l}</w:t></w:r></w:p>`).join('');
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${paras}</w:body></w:document>`);
  return Buffer.from(await zip.generateAsync({ type: 'uint8array' }));
}

/** A small .xlsx: one sheet, `rows` of text cells from A1. It has a styles part, as every real
 * workbook does: without one Craft Sheets puts up a warning that takes the keyboard. */
export async function makeXlsx(rows: string[][]): Promise<Buffer> {
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>',
  );
  zip.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
  zip.file('xl/workbook.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>');
  zip.file('xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
  zip.file(
    'xl/styles.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>',
  );
  const col = (i: number) => String.fromCharCode(65 + i);
  const data = rows.map((row, r) => `<row r="${r + 1}">${row.map((v, c) => `<c r="${col(c)}${r + 1}" t="inlineStr"><is><t>${v}</t></is></c>`).join('')}</row>`).join('');
  zip.file('xl/worksheets/sheet1.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${data}</sheetData></worksheet>`);
  return Buffer.from(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
}

// The text of a .docx, .odt or .xlsx: the bench's reader, so both agree.
export { documentText };

export async function upload(name: string, bytes: Buffer): Promise<string> {
  const res = await fetch(`${NC}/test/files`, { method: 'POST', body: JSON.stringify({ name, base64: bytes.toString('base64') }) });
  return ((await res.json()) as { id: string }).id;
}

export async function token(fileId: string, extra: Record<string, unknown> = {}): Promise<string> {
  const res = await fetch(`${NC}/test/tokens`, { method: 'POST', body: JSON.stringify({ fileId, ...extra }) });
  return ((await res.json()) as { token: string }).token;
}

export async function stored(fileId: string): Promise<{ bytes: Buffer; mtime: string; text: string }> {
  const r = (await (await fetch(`${NC}/test/files/${fileId}`)).json()) as { base64: string; mtime: string };
  const bytes = Buffer.from(r.base64, 'base64');
  return { bytes, mtime: r.mtime, text: await documentText(bytes).catch(() => '') };
}

export async function wopiLog(): Promise<Array<{ method: string; path: string; override?: string; status: number; proof: string; timestamp?: string; autosave?: string }>> {
  return (await fetch(`${NC}/test/log`)).json() as never;
}

/** Open a file the way richdocuments does and wait for the editor to report it loaded. */
export async function openDocument(page: Page, fileId: string, tok: string, opts: { readonly?: boolean } = {}): Promise<void> {
  page.on('pageerror', (e) => console.error('page error:', e.message));
  await page.goto(`${NC}/open.html?file=${fileId}&token=${tok}&office=${encodeURIComponent(OFFICE)}${opts.readonly ? '&readonly' : ''}`);
  await waitForMessage(page, 'App_LoadingStatus', { Status: 'Document_Loaded' }, 120_000);
}

export async function waitForMessage(page: Page, id: string, values: Record<string, unknown> = {}, timeout = 60_000): Promise<Record<string, unknown>> {
  const handle = await page.waitForFunction(
    ([mid, vals]) => (window as unknown as { __nc: Array<{ MessageId: string; Values: Record<string, unknown> }> }).__nc.find((m) => m.MessageId === mid && Object.entries(vals).every(([k, v]) => m.Values[k] === v)),
    [id, values] as const,
    { timeout },
  );
  return (await handle.jsonValue()) as Record<string, unknown>;
}

export function messages(page: Page): Promise<Array<{ MessageId: string; Values: Record<string, unknown> }>> {
  return page.evaluate(() => (window as unknown as { __nc: Array<{ MessageId: string; Values: Record<string, unknown> }> }).__nc);
}

/** Click into the document body (the editor draws on a canvas two frames down). */
export async function focusDocument(page: Page): Promise<void> {
  await page.waitForTimeout(1500);
  const box = (await page.locator('iframe').boundingBox())!;
  await page.mouse.click(box.x + box.width / 2, box.y + box.height * 0.45);
  await page.keyboard.press('Control+End');
}

/** Call the editor's API (craft-collab-embed's CraftEditor) in the shim's host page, wherever
 * Nextcloud framed it. */
export function editorCall<T>(page: Page, fn: string, ...args: unknown[]): Promise<T> {
  const host = page.frames().find((f) => f.url().includes('/browser/wc/'));
  if (!host) throw new Error('no shim host page in this tab');
  return host.evaluate(
    ([f, a]) => (window as unknown as { wordcraftWopi: { editor: Record<string, (...x: unknown[]) => Promise<unknown>> } }).wordcraftWopi.editor[f as string]!(...(a as unknown[])),
    [fn, args] as const,
  ) as Promise<T>;
}

/** Type `text` into the selected spreadsheet cell and commit it (Collabora Calc and Craft Sheets). */
export async function typeIntoCell(page: Page, text: string): Promise<void> {
  // F2 and a moment first: Craft Sheets 2.0.0 drops a keystroke that arrives while it opens the
  // cell for editing.
  await page.keyboard.press('F2');
  await page.waitForTimeout(400);
  await page.keyboard.type(text, { delay: 30 });
  await page.keyboard.press('Enter');
}

/** typeIntoCell, checked through the editor's API: on a loaded machine Craft Sheets 2.0.0 can
 * still lose the first keystrokes while it opens a cell. The editor takes keys and API calls on
 * its own schedule, so this waits for the selected cell to settle, types, then reads the cell back
 * for up to 5 s; a cell that doesn't hold all of `text` by then is cleared and typed again, up to
 * three times. Craft Sheets only (it reads the shim's host page). */
export async function typeIntoCellChecked(page: Page, text: string): Promise<void> {
  const active = await settledSelection(page);
  let value: unknown;
  for (let attempt = 1; ; attempt++) {
    await typeIntoCell(page, text);
    const end = Date.now() + 5000;
    for (;;) {
      value = (await editorCall<{ values: unknown[][] }>(page, 'getRange', active)).values[0]?.[0] ?? null;
      if (value === text) return;
      if (Date.now() > end) break;
      await page.waitForTimeout(250);
    }
    if (attempt === 3) throw new Error(`Craft Sheets lost keystrokes of "${text}" three times; ${active} holds ${JSON.stringify(value)}`);
    // Clear what landed, and go back to the cell (Enter moved the selection down).
    await editorCall(page, 'setRange', active, [['']]);
    await page.keyboard.press('ArrowUp');
    await settledSelection(page);
  }
}

/** The active cell once two reads 250 ms apart agree (the keys sent before have been handled). */
async function settledSelection(page: Page): Promise<string> {
  let last = '';
  for (let i = 0; i < 40; i++) {
    await page.waitForTimeout(250);
    const { active } = await editorCall<{ active: string }>(page, 'getSelection');
    if (active === last) return active;
    last = active;
  }
  return last;
}

export async function eventually<T>(fn: () => Promise<T>, check: (v: T) => boolean, what: string, timeout = 30_000): Promise<T> {
  const end = Date.now() + timeout;
  for (;;) {
    const v = await fn();
    if (check(v)) return v;
    if (Date.now() > end) throw new Error(`timed out waiting for ${what}; last: ${JSON.stringify(v).slice(0, 500)}`);
    await new Promise((r) => setTimeout(r, 300));
  }
}

export { expect };
