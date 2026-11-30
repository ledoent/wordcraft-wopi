import JSZip from 'jszip';
import { expect, type Page } from '@playwright/test';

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

/** The text of a .docx or .odt (every w:t / text:p run, in order). */
export async function documentText(bytes: Buffer): Promise<string> {
  const zip = await JSZip.loadAsync(bytes);
  const docx = zip.file('word/document.xml');
  if (docx) {
    const xml = await docx.async('string');
    return [...xml.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/g)].map((p) => [...p[0].matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((t) => t[1]).join('')).join('\n');
  }
  const odt = zip.file('content.xml');
  if (odt) return (await odt.async('string')).replace(/<text:(p|h)[^>]*>/g, '\n').replace(/<[^>]+>/g, '');
  throw new Error('not a docx or odt');
}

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

export async function wopiLog(): Promise<Array<{ method: string; path: string; override?: string; status: number; proof: string; timestamp?: string }>> {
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
