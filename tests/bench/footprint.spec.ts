// What the office server costs: its container's memory and CPU while idle, with one editor, one
// workbook, one deck, five editors in one document and five documents open; how long a document takes to open; how much
// the browser receives; and how much memory the browser uses.
//   BACKEND=wordcraft pnpm bench footprint
import { execFileSync, spawn } from 'node:child_process';
import { mkdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test, type Browser, type Page } from '@playwright/test';
import { BACKEND, focusDocument, makeDocx, makePptx, makeXlsx, openInOffice, signedIn, unique, uploadToWorkshop } from '../e2e/nextcloud.js';

const CONTAINER = `wordcraft-wopi-${BACKEND}-1`;
const OFFICE = '://office.localhost:8080';
const SAMPLE_MS = 1000;
const MiB = 1048576;
const results: Record<string, unknown> = {};

interface Sample {
  memMiB: number;
  cpuPct: number;
}

/** docker stats for the office container until stopped: a sample about every 1–2 s, since each call takes a moment itself. */
function sampler(): { stop: () => Sample[] } {
  const samples: Sample[] = [];
  let stopped = false;
  const tick = () => {
    if (stopped) return;
    const p = spawn('docker', ['stats', '--no-stream', '--format', '{{.MemUsage}}|{{.CPUPerc}}', CONTAINER]);
    let out = '';
    p.stdout.on('data', (d: Buffer) => (out += d.toString()));
    p.on('close', () => {
      const [mem, cpu] = out.trim().split('|');
      const m = /([\d.]+)\s*(KiB|MiB|GiB|B)/.exec(mem ?? '');
      if (m) {
        const n = Number(m[1]) * ({ B: 1 / MiB, KiB: 1 / 1024, MiB: 1, GiB: 1024 } as Record<string, number>)[m[2]!]!;
        samples.push({ memMiB: n, cpuPct: Number((cpu ?? '0').replace('%', '')) });
      }
      setTimeout(tick, SAMPLE_MS);
    });
  };
  tick();
  return {
    stop: () => {
      stopped = true;
      return [...samples];
    },
  };
}

/** Average and peak, or nothing at all if docker stats never answered (rather than a misleading 0). */
const summary = (s: Sample[]) => ({
  samples: s.length,
  memMiB: s.length ? { avg: round(avg(s.map((x) => x.memMiB))), max: round(Math.max(...s.map((x) => x.memMiB))) } : null,
  cpuPct: s.length ? { avg: round(avg(s.map((x) => x.cpuPct))), max: round(Math.max(...s.map((x) => x.cpuPct))) } : null,
});
const avg = (xs: number[]) => xs.reduce((a, b) => a + b, 0) / xs.length;
const round = (n: number) => Math.round(n * 10) / 10;
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));

/** Resident memory of the test browser's processes, in MiB (Linux). */
function browserRssMiB(): number | null {
  try {
    const out = execFileSync('ps', ['-eo', 'rss,args'], { encoding: 'utf8' });
    const kib = out
      .split('\n')
      .filter((l) => /chrome|chromium/i.test(l) && !/ps -eo/.test(l))
      .reduce((sum, l) => sum + (Number(l.trim().split(/\s+/)[0]) || 0), 0);
    return round(kib / 1024);
  } catch {
    return null;
  }
}

function rssDelta(before: number | null) {
  const after = browserRssMiB();
  return before === null || after === null ? null : { before, after, added: round(after - before) };
}

/**
 * Bytes the page receives from the office server: HTTP responses and WebSocket frames. Collabora
 * draws on the server and streams tiles over its WebSocket, so HTTP alone would undercount it.
 */
function received(page: Page): () => number {
  let bytes = 0;
  page.on('requestfinished', (req) => {
    if (!req.url().includes(OFFICE)) return;
    void req
      .sizes()
      .then((s) => (bytes += s.responseBodySize + s.responseHeadersSize))
      .catch(() => {});
  });
  page.on('websocket', (ws) => {
    if (!ws.url().includes(OFFICE)) return;
    ws.on('framereceived', (f) => (bytes += typeof f.payload === 'string' ? Buffer.byteLength(f.payload) : f.payload.length));
  });
  return () => bytes;
}

/**
 * Open the files for each user in turn (each in a fresh browser context, so every open is cold),
 * then type a little in each, all while sampling the office container. Records under `key`:
 * per-open time and bytes received by the time it opened, bytes received over the whole scenario,
 * opens that failed, the container's memory and CPU, and the browser memory added.
 */
async function scenario(browser: Browser, key: string, users: string[], fileIds: string[]): Promise<void> {
  const rssBefore = browserRssMiB();
  const s = sampler();
  const opened: Array<{ page: Page; bytes: () => number }> = [];
  const loadMs: number[] = [];
  const toOpenMiB: number[] = [];
  let failedOpens = 0;
  for (const [i, user] of users.entries()) {
    const page = await signedIn(browser, user);
    const bytes = received(page);
    const t0 = Date.now();
    try {
      await openInOffice(page, fileIds[i % fileIds.length]!);
    } catch (e) {
      // A document that never opens (richdocuments' own timeout, say) is a result, not an abort.
      console.warn(`${user}: open failed: ${(e as Error).message.split('\n')[0]}`);
      failedOpens++;
      await page.context().close();
      continue;
    }
    loadMs.push(Date.now() - t0);
    await page.waitForTimeout(1000);
    toOpenMiB.push(round(bytes() / MiB));
    opened.push({ page, bytes });
  }
  for (const [i, { page }] of opened.entries()) {
    await focusDocument(page);
    await page.keyboard.type(` footprint-${i} `.repeat(4), { delay: 15 });
  }
  await sleep(15_000);
  results[key] = {
    ...summary(s.stop()),
    loadMs,
    transferMiB: toOpenMiB,
    sessionMiB: opened.map(({ bytes }) => round(bytes() / MiB)),
    failedOpens,
    browserRssMiB: rssDelta(rssBefore),
  };
  for (const { page } of opened) await page.context().close();
}

const docx = async (prefix: string) => uploadToWorkshop(`${unique(prefix)}.docx`, await makeDocx([prefix]));
const xlsx = async (prefix: string) => uploadToWorkshop(`${unique(prefix)}.xlsx`, await makeXlsx([[prefix, '1'], ['second row', '2']]));
const pptx = async (prefix: string) => uploadToWorkshop(`${unique(prefix)}.pptx`, await makePptx([prefix, 'Second slide']));
const EDITORS = ['editor1', 'editor2', 'editor3', 'editor4', 'editor5'];

test.describe.configure({ mode: 'serial' });

test.afterAll(() => {
  mkdirSync('test-results', { recursive: true });
  let image: number | null = null;
  try {
    const ref = execFileSync('docker', ['inspect', '--format', '{{.Image}}', CONTAINER], { encoding: 'utf8' }).trim();
    image = round(Number(execFileSync('docker', ['image', 'inspect', '--format', '{{.Size}}', ref], { encoding: 'utf8' }).trim()) / MiB);
  } catch {}
  writeFileSync(join('test-results', `bench-${BACKEND}.json`), JSON.stringify({ backend: BACKEND, container: CONTAINER, imageMiB: image, scenarios: results }, null, 2));
});

test('idle', async () => {
  const s = sampler();
  await sleep(20_000);
  results.idle = summary(s.stop());
});

test('one editor', async ({ browser }) => {
  await scenario(browser, 'oneEditor', ['owner'], [await docx('one-editor')]);
});

test('one workbook', async ({ browser }) => {
  await scenario(browser, 'oneWorkbook', ['owner'], [await xlsx('one-workbook')]);
});

test('one deck', async ({ browser }) => {
  await scenario(browser, 'oneDeck', ['owner'], [await pptx('one-deck')]);
});

test('five editors, one document', async ({ browser }) => {
  await scenario(browser, 'fiveEditorsOneDoc', EDITORS, [await docx('five-editors')]);
});

test('five documents', async ({ browser }) => {
  const ids = [];
  for (let i = 0; i < EDITORS.length; i++) ids.push(await docx(`document-${i}`));
  await scenario(browser, 'fiveDocs', EDITORS, ids);
});
