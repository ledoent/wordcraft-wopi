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

const DECK_NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const SP_TREE_ROOT = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>';
const THEME = `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Test"><a:themeElements><a:clrScheme name="Test">${[
  ['dk1', '000000'], ['lt1', 'FFFFFF'], ['dk2', '1F497D'], ['lt2', 'EEECE1'], ['accent1', '4F81BD'], ['accent2', 'C0504D'],
  ['accent3', '9BBB59'], ['accent4', '8064A2'], ['accent5', '4BACC6'], ['accent6', 'F79646'], ['hlink', '0000FF'], ['folHlink', '800080'],
].map(([n, c]) => `<a:${n}><a:srgbClr val="${c}"/></a:${n}>`).join('')}</a:clrScheme><a:fontScheme name="Test"><a:majorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme><a:fmtScheme name="Test"><a:fillStyleLst>${'<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'.repeat(3)}</a:fillStyleLst><a:lnStyleLst>${'<a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'.repeat(3)}</a:lnStyleLst><a:effectStyleLst>${'<a:effectStyle><a:effectLst/></a:effectStyle>'.repeat(3)}</a:effectStyleLst><a:bgFillStyleLst>${'<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'.repeat(3)}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`;

/** A minimal .odp, which the shim doesn't open (Craft Slides shows it as a blank deck). */
export async function makeOdp(): Promise<Buffer> {
  const zip = new JSZip();
  zip.file('mimetype', 'application/vnd.oasis.opendocument.presentation', { compression: 'STORE' });
  zip.file('content.xml', '<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"/>');
  return Buffer.from(await zip.generateAsync({ type: 'uint8array' }));
}

/** A small .pptx: one slide per entry of `titles`, each a text box holding it. Complete enough
 * (master, layout, theme) for PowerPoint, Collabora and Craft Slides alike. */
export async function makePptx(titles: string[]): Promise<Buffer> {
  const zip = new JSZip();
  const override = (part: string, type: string) => `<Override PartName="/${part}" ContentType="application/vnd.openxmlformats-officedocument.${type}"/>`;
  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${override('ppt/presentation.xml', 'presentationml.presentation.main+xml')}${override('ppt/slideMasters/slideMaster1.xml', 'presentationml.slideMaster+xml')}${override('ppt/slideLayouts/slideLayout1.xml', 'presentationml.slideLayout+xml')}${override('ppt/theme/theme1.xml', 'theme+xml')}${titles.map((_, i) => override(`ppt/slides/slide${i + 1}.xml`, 'presentationml.slide+xml')).join('')}</Types>`,
  );
  const rels = (items: Array<[string, string]>) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items.map(([type, target], i) => `<Relationship Id="rId${i + 1}" Type="${REL}/${type}" Target="${target}"/>`).join('')}</Relationships>`;
  zip.file('_rels/.rels', rels([['officeDocument', 'ppt/presentation.xml']]));
  zip.file(
    'ppt/presentation.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:presentation ${DECK_NS}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst>${titles.map((_, i) => `<p:sldId id="${256 + i}" r:id="rId${i + 3}"/>`).join('')}</p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`,
  );
  zip.file('ppt/_rels/presentation.xml.rels', rels([['slideMaster', 'slideMasters/slideMaster1.xml'], ['theme', 'theme/theme1.xml'], ...titles.map((_, i): [string, string] => ['slide', `slides/slide${i + 1}.xml`])]));
  zip.file(
    'ppt/slideMasters/slideMaster1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldMaster ${DECK_NS}><p:cSld><p:spTree>${SP_TREE_ROOT}</p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>`,
  );
  zip.file('ppt/slideMasters/_rels/slideMaster1.xml.rels', rels([['slideLayout', '../slideLayouts/slideLayout1.xml'], ['theme', '../theme/theme1.xml']]));
  zip.file('ppt/slideLayouts/slideLayout1.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldLayout ${DECK_NS} type="blank"><p:cSld name="Blank"><p:spTree>${SP_TREE_ROOT}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`);
  zip.file('ppt/slideLayouts/_rels/slideLayout1.xml.rels', rels([['slideMaster', '../slideMasters/slideMaster1.xml']]));
  zip.file('ppt/theme/theme1.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>${THEME}`);
  titles.forEach((title, i) => {
    zip.file(
      `ppt/slides/slide${i + 1}.xml`,
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${DECK_NS}><p:cSld><p:spTree>${SP_TREE_ROOT}<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title ${i + 1}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="457200"/><a:ext cx="8229600" cy="1143000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="3200"/><a:t>${title}</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`,
    );
    zip.file(`ppt/slides/_rels/slide${i + 1}.xml.rels`, rels([['slideLayout', '../slideLayouts/slideLayout1.xml']]));
  });
  return Buffer.from(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
}

// The text of a .docx, .odt, .xlsx or .pptx: the bench's reader, so both agree.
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

/** Abort the page's autosave uploads, so only a save the test makes (Ctrl+S, ✕) can reach the file. */
export async function holdAutosaves(page: Page): Promise<void> {
  await page.route('**/api/session/*/save', (route) => (route.request().headers()['x-save-reason'] === 'autosave' ? route.abort() : route.continue()));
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
