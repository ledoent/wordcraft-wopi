// scripts/report.mjs: the Markdown the results workflow publishes, from a small results directory.
import { execFileSync } from 'node:child_process';
import { mkdirSync, mkdtempSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';

const counts = { paragraphs: 3, headings: 1, listItems: 0, tables: 0, pictures: 0, comments: 0, trackedChanges: 2, boldRuns: 1 };
const book = { sheets: 2, cells: 20, formulas: 7, merges: 1, conditionalFormats: 1, validations: 1, names: 1, charts: 1, comments: 1, frozenPanes: 1 };
const deck = { slides: 5, tables: 1, pictures: 1, charts: 1, notes: 1 };

function results(): string {
  const dir = mkdtempSync(join(tmpdir(), 'report-'));
  const json = (path: string, v: unknown) => {
    mkdirSync(join(dir, path, '..'), { recursive: true });
    writeFileSync(join(dir, path), JSON.stringify(v));
  };
  const editing = (loadMs: number[], transferMiB: number[], sessionMiB: number[]) => ({ memMiB: { avg: 100, max: 110 }, cpuPct: { avg: 5, max: 20 }, loadMs, transferMiB, sessionMiB, failedOpens: 0, browserRssMiB: { added: 600 } });
  json('bench-collabora.json', { imageMiB: 1258, scenarios: { idle: { memMiB: { avg: 547, max: 550 }, cpuPct: { avg: 1, max: 2 } }, oneEditor: editing([9100, 8300], [1.5], [6.2]) } });
  // Collabora: two opens, so the median is their mean. WordCraft's run lost its docker stats for one scenario: no figures, not zeros.
  json('bench-wordcraft.json', { imageMiB: 432, scenarios: { idle: { samples: 0, memMiB: null, cpuPct: null }, oneEditor: editing([7800, 7000, 9000], [15.9], [16]) } });
  json('fidelity-collabora/results.json', { files: { 'a.docx': { formatKept: true, textIdentical: true, before: counts, after: counts }, 'b.xlsx': { formatKept: true, textIdentical: true, before: book, after: book }, 'c.pptx': { formatKept: true, textIdentical: true, before: deck, after: deck } } });
  json('fidelity-wordcraft/results.json', { files: { 'a.docx': { formatKept: true, textIdentical: false, before: counts, after: { ...counts, trackedChanges: 0 } }, 'b.xlsx': { formatKept: true, textIdentical: true, before: book, after: { ...book, charts: 0 } }, 'c.pptx': { formatKept: true, textIdentical: true, before: deck, after: { ...deck, notes: 0 } } } });
  json('render/render-compare.json', { 'a.docx': { collabora: { changedPct: 0.07, sizeChanged: false }, wordcraft: { changedPct: 0.98, sizeChanged: true } } });
  return execFileSync('node', ['scripts/report.mjs', dir], { encoding: 'utf8' });
}

describe('report.mjs', () => {
  const md = results();
  const row = (start: string) => md.split('\n').find((l) => l.startsWith(start));

  it('puts both backends side by side, with missing figures shown as missing', () => {
    expect(row('| Idle |')).toBe('| Idle | 547 / 550 MiB | – / – | 1 / 2% | – / – |');
    // Every scenario with editors open is in the server table too, measured or not.
    expect(row('| One workbook |')).toBe('| One workbook | – / – | – / – | – / – | – / – |');
    expect(md).toContain('Image size: Collabora 1258 MiB, WordCraft 432 MiB.');
  });

  it('reports median open time and what each tab received', () => {
    expect(row('| One editor | Open time')).toBe('| One editor | Open time (median) | 8700 ms | 7800 ms |');
    expect(row('| One editor | Received to open')).toBe('| One editor | Received to open (median per tab) | 1.5 MiB | 15.9 MiB |');
    expect(row('| One editor | Received over')).toBe('| One editor | Received over the scenario (median per tab) | 6.2 MiB | 16 MiB |');
    expect(row('| Five documents | Open time')).toBe('| Five documents | Open time (median) | – | – |');
  });

  it('shows each structure count, in bold where a round trip changed it', () => {
    expect(row('| a.docx | collabora |')).toBe('| a.docx | collabora | yes | yes | 3 | 1 | 0 | 0 | 0 | 0 | 2 | 1 | 0.07% |');
    expect(row('| a.docx | wordcraft |')).toBe('| a.docx | wordcraft | yes | **no** | 3 | 1 | 0 | 0 | 0 | 0 | **2 → 0** | 1 | 0.98%, page size changed |');
  });

  it('gives workbooks their own table, with a workbook’s counts and no page render', () => {
    expect(md).toContain('### Spreadsheets\n\n| File | Backend | Format kept | Text identical | Sheets | Cells | Formulas | Merged ranges | Conditional formats | Validations | Names | Charts | Comments | Frozen panes |');
    expect(row('| b.xlsx | wordcraft |')).toBe('| b.xlsx | wordcraft | yes | yes | 2 | 20 | 7 | 1 | 1 | 1 | 1 | **1 → 0** | 1 | 1 |');
    expect(md.indexOf('### Documents')).toBeLessThan(md.indexOf('### Spreadsheets'));
  });

  it('gives decks their own table too', () => {
    expect(md).toContain('### Presentations\n\n| File | Backend | Format kept | Text identical | Slides | Tables | Pictures | Charts | Slides with notes |');
    expect(row('| c.pptx | wordcraft |')).toBe('| c.pptx | wordcraft | yes | yes | 5 | 1 | 1 | 1 | **1 → 0** |');
  });
});
