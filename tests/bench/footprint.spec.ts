// What the office server costs: its container's memory and CPU while idle, with one editor, five
// editors in one document and five documents open; how long a document takes to open; how much
// the browser downloads; and how much memory the browser uses.
//   BACKEND=wordcraft npx playwright test -c playwright.bench.config.ts footprint
import { execFileSync, spawn } from 'node:child_process';
import { mkdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test, type Browser, type Page } from '@playwright/test';
import { BACKEND, focusDocument, makeDocx, openInOffice, signedIn, unique, uploadToWorkshop } from '../e2e/nextcloud.js';

const CONTAINER = `wordcraft-wopi-${BACKEND}-1`;
const SAMPLE_MS = 1000;
const results: Record<string, unknown> = {};

interface Sample {
  memMiB: number;
  cpuPct: number;
}

/** docker stats for the office container, once a second, until stopped. */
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
        const n = Number(m[1]) * ({ B: 1 / 1048576, KiB: 1 / 1024, MiB: 1, GiB: 1024 } as Record<string, number>)[m[2]!]!;
        samples.push({ memMiB: n, cpuPct: Number((cpu ?? '0').replace('%', '')) });
      }
      setTimeout(tick, SAMPLE_MS);
    });
  };
  tick();
  return {
    stop: () => {
      stopped = true;
      return samples;
    },
  };
}

const summary = (s: Sample[]) => ({
  samples: s.length,
  memMiB: { avg: round(avg(s.map((x) => x.memMiB))), max: round(Math.max(...s.map((x) => x.memMiB))) },
  cpuPct: { avg: round(avg(s.map((x) => x.cpuPct))), max: round(Math.max(...s.map((x) => x.cpuPct))) },
});
const avg = (xs: number[]) => (xs.length ? xs.reduce((a, b) => a + b, 0) / xs.length : 0);
const round = (n: number) => Math.round(n * 10) / 10;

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

/** Open the file for each user, typing a little in each; returns load times and bytes downloaded. */
async function openAll(browser: Browser, users: string[], fileIds: string[]): Promise<{ pages: Page[]; loadMs: number[]; transferMiB: number[]; failedOpens: number }> {
  const pages: Page[] = [];
  const loadMs: number[] = [];
  const transferMiB: number[] = [];
  let failedOpens = 0;
  for (const [i, user] of users.entries()) {
    const page = await signedIn(browser, user);
    let bytes = 0;
    page.on('requestfinished', (req) => {
      if (!req.url().startsWith('http://office.localhost:8080')) return;
      void req
        .sizes()
        .then((s) => (bytes += s.responseBodySize + s.responseHeadersSize))
        .catch(() => {});
    });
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
    transferMiB.push(round(bytes / 1048576));
    pages.push(page);
  }
  for (const [i, page] of pages.entries()) {
    await focusDocument(page);
    await page.keyboard.type(` footprint-${i} `.repeat(4), { delay: 15 });
  }
  return { pages, loadMs, transferMiB, failedOpens };
}

test.describe.configure({ mode: 'serial' });

test.afterAll(() => {
  mkdirSync('test-results', { recursive: true });
  let image: number | null = null;
  try {
    const ref = execFileSync('docker', ['inspect', '--format', '{{.Image}}', CONTAINER], { encoding: 'utf8' }).trim();
    image = round(Number(execFileSync('docker', ['image', 'inspect', '--format', '{{.Size}}', ref], { encoding: 'utf8' }).trim()) / 1048576);
  } catch {}
  writeFileSync(join('test-results', `bench-${BACKEND}.json`), JSON.stringify({ backend: BACKEND, container: CONTAINER, imageMiB: image, scenarios: results }, null, 2));
});

test('idle', async () => {
  const s = sampler();
  await new Promise((r) => setTimeout(r, 20_000));
  results.idle = summary(s.stop());
});

test('one editor', async ({ browser }) => {
  const id = await uploadToWorkshop(`${unique('fp1')}.docx`, await makeDocx(['One editor']));
  const rssBefore = browserRssMiB();
  const s = sampler();
  const { pages, loadMs, transferMiB, failedOpens } = await openAll(browser, ['owner'], [id]);
  await (pages[0] ?? null)?.waitForTimeout(15_000);
  results.oneEditor = { ...summary(s.stop()), loadMs, transferMiB, failedOpens, browserRssMiB: rssDelta(rssBefore) };
  for (const p of pages) await p.context().close();
});

test('five editors, one document', async ({ browser }) => {
  const id = await uploadToWorkshop(`${unique('fp5')}.docx`, await makeDocx(['Five editors']));
  const rssBefore = browserRssMiB();
  const s = sampler();
  const { pages, loadMs, transferMiB, failedOpens } = await openAll(browser, ['editor1', 'editor2', 'editor3', 'editor4', 'editor5'], [id]);
  await (pages[0] ?? null)?.waitForTimeout(15_000);
  results.fiveEditorsOneDoc = { ...summary(s.stop()), loadMs, transferMiB, failedOpens, browserRssMiB: rssDelta(rssBefore) };
  for (const p of pages) await p.context().close();
});

test('five documents', async ({ browser }) => {
  const ids = [];
  for (let i = 0; i < 5; i++) ids.push(await uploadToWorkshop(`${unique(`fpd${i}`)}.docx`, await makeDocx([`Document ${i}`])));
  const rssBefore = browserRssMiB();
  const s = sampler();
  const { pages, loadMs, transferMiB, failedOpens } = await openAll(browser, ['editor1', 'editor2', 'editor3', 'editor4', 'editor5'], ids);
  await (pages[0] ?? null)?.waitForTimeout(15_000);
  results.fiveDocs = { ...summary(s.stop()), loadMs, transferMiB, failedOpens, browserRssMiB: rssDelta(rssBefore) };
  for (const p of pages) await p.context().close();
});

function rssDelta(before: number | null) {
  const after = browserRssMiB();
  return before === null || after === null ? null : { before, after, added: round(after - before) };
}
