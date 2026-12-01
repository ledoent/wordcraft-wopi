// Round-trip fidelity: open each corpus file in the backend, add one word (at the end of a
// document, in an empty cell of a workbook, on the first slide of a deck), let it save, and
// compare what Nextcloud then holds with the original.
//   CORPUS=test-results/corpus BACKEND=wordcraft pnpm bench fidelity
import { existsSync, mkdirSync, readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from '@playwright/test';
import { addTextToSlide, BACKEND, eventually, focusDocument, openInOffice, saveNow, signedIn, typeInEmptyCell, unique, uploadToWorkshop, workshopFile } from '../e2e/nextcloud.js';
import { normaliseText, structureOf } from './structure.js';

const CORPUS = process.env.CORPUS ?? 'test-results/corpus';
const OUT = join('test-results', `fidelity-${BACKEND}`);
const MARK = 'RTMARK';
const results: Record<string, unknown> = {};
if (!existsSync(CORPUS)) throw new Error(`No corpus at ${CORPUS}. Make one with tests/bench/make_corpus.py (README: Benchmarks).`);

test.afterAll(() => {
  mkdirSync(OUT, { recursive: true });
  writeFileSync(join(OUT, 'results.json'), JSON.stringify({ backend: BACKEND, files: results }, null, 2));
});

for (const file of readdirSync(CORPUS).filter((f) => /\.(docx|odt|xlsx|pptx)$/.test(f)).sort()) {
  test(`round trip: ${file}`, async ({ browser }) => {
    const original = readFileSync(join(CORPUS, file));
    const name = `${unique('rt')}-${file}`;
    const id = await uploadToWorkshop(name, original);
    const page = await signedIn(browser, 'owner');
    const t0 = Date.now();
    await openInOffice(page, id);
    const loadMs = Date.now() - t0;
    if (file.endsWith('.xlsx')) {
      await typeInEmptyCell(page, MARK);
    } else if (file.endsWith('.pptx')) {
      await addTextToSlide(page, MARK);
    } else {
      await focusDocument(page);
      // Clicking may select whatever is under the pointer (a picture); collapse the selection to
      // the very end before typing, so the marker is appended and replaces nothing.
      await page.keyboard.press('Escape');
      await page.keyboard.press('Control+End');
      await page.keyboard.press('End');
      await page.keyboard.type(` ${MARK}`, { delay: 30 });
    }
    await saveNow(page);
    const saved = await eventually(() => workshopFile(name), (f) => f.text.includes(MARK), `${file} to save`, 90_000);
    await page.context().close();
    mkdirSync(OUT, { recursive: true });
    writeFileSync(join(OUT, file), saved.bytes);
    const before = await structureOf(original);
    // The marker is left out of what is compared: a workbook's cell isn't counted, a deck drops it
    // from its paragraphs.
    const after = await structureOf(saved.bytes, MARK);
    const textBefore = normaliseText(before.text);
    const textAfter = normaliseText(after.text.replace(` ${MARK}`, '').replace(MARK, ''));
    results[file] = {
      loadMs,
      bytesBefore: original.length,
      bytesAfter: saved.bytes.length,
      formatKept: before.format === after.format,
      textIdentical: textBefore === textAfter,
      before: { ...before, text: undefined },
      after: { ...after, text: undefined },
      textBefore: textBefore.slice(0, 2000),
      textAfter: textAfter.slice(0, 2000),
    };
  });
}
