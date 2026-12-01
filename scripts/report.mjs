#!/usr/bin/env node
// Merge the bench, fidelity and render results into one Markdown report.
//   node scripts/report.mjs <results-dir> > results.md
import { existsSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const dir = process.argv[2] ?? 'test-results';
const read = (p) => (existsSync(join(dir, p)) ? JSON.parse(readFileSync(join(dir, p), 'utf8')) : null);
const backends = ['collabora', 'wordcraft'];
const bench = Object.fromEntries(backends.map((b) => [b, read(`bench-${b}.json`)]));
const fidelity = Object.fromEntries(backends.map((b) => [b, read(`fidelity-${b}/results.json`)]));
const render = read('render/render-compare.json');
const fmt = (v, unit = '') => (v === null || v === undefined || Number.isNaN(v) ? '–' : `${v}${unit}`);
/** Page 1 pixels changed against the original; a different page size makes the figure a lower bound. */
const pixels = (px) => (!px ? '–' : px.error ? px.error : `${fmt(px.changedPct, '%')}${px.sizeChanged ? ', page size changed' : ''}`);
const median = (xs) => {
  if (!xs?.length) return null;
  const s = [...xs].sort((a, b) => a - b);
  const m = Math.floor(s.length / 2);
  return s.length % 2 ? s[m] : Math.round(((s[m - 1] + s[m]) / 2) * 10) / 10;
};

/** The scenarios with editors open (tests/bench/footprint.spec.ts), in report order. */
const SCENARIOS = [
  ['oneEditor', 'One editor'],
  ['oneWorkbook', 'One workbook'],
  ['oneDeck', 'One deck'],
  ['fiveEditorsOneDoc', 'Five editors, one document'],
  ['fiveDocs', 'Five documents'],
];
const lines = [];
lines.push('## Server footprint (office container)', '');
lines.push('| Scenario | Collabora memory avg / max | WordCraft memory avg / max | Collabora CPU avg / max | WordCraft CPU avg / max |', '| --- | --- | --- | --- | --- |');
for (const [key, label] of [['idle', 'Idle'], ...SCENARIOS]) {
  const c = bench.collabora?.scenarios?.[key];
  const w = bench.wordcraft?.scenarios?.[key];
  lines.push(`| ${label} | ${fmt(c?.memMiB?.avg)} / ${fmt(c?.memMiB?.max, ' MiB')} | ${fmt(w?.memMiB?.avg)} / ${fmt(w?.memMiB?.max, ' MiB')} | ${fmt(c?.cpuPct?.avg)} / ${fmt(c?.cpuPct?.max, '%')} | ${fmt(w?.cpuPct?.avg)} / ${fmt(w?.cpuPct?.max, '%')} |`);
}
lines.push('', `Image size: Collabora ${fmt(bench.collabora?.imageMiB, ' MiB')}, WordCraft ${fmt(bench.wordcraft?.imageMiB, ' MiB')}.`, '');
lines.push('## Browser side', '');
lines.push(
  'Every open is cold (a fresh browser context). *Received* counts HTTP and WebSocket bytes from the office server: up to the moment the document is open, and over the whole scenario (typing, then 15 s more), which is where an editor drawn on the server keeps streaming.',
  '',
);
lines.push('| Scenario | Measure | Collabora | WordCraft |', '| --- | --- | --- | --- |');
const measures = [
  ['Open time (median)', (s) => fmt(median(s?.loadMs), ' ms')],
  ['Opens that failed', (s) => fmt(s?.failedOpens)],
  ['Received to open (median per tab)', (s) => fmt(median(s?.transferMiB), ' MiB')],
  ['Received over the scenario (median per tab)', (s) => fmt(median(s?.sessionMiB), ' MiB')],
  ['Browser memory added', (s) => fmt(s?.browserRssMiB?.added, ' MiB')],
];
for (const [key, label] of SCENARIOS) {
  for (const [measure, show] of measures) lines.push(`| ${label} | ${measure} | ${show(bench.collabora?.scenarios?.[key])} | ${show(bench.wordcraft?.scenarios?.[key])} |`);
}
lines.push('', '## Round-trip fidelity');
// One table per kind of file, each with the counts its reader (tests/bench/structure.ts) takes.
const families = [
  {
    title: 'Documents',
    match: /\.(docx|odt)$/,
    counts: [['paragraphs', 'Paragraphs'], ['headings', 'Headings'], ['listItems', 'List items'], ['tables', 'Tables'], ['pictures', 'Pictures'], ['comments', 'Comments'], ['trackedChanges', 'Tracked changes'], ['boldRuns', 'Bold runs']],
    pixels: true,
  },
  {
    title: 'Spreadsheets',
    match: /\.xlsx$/,
    counts: [['sheets', 'Sheets'], ['cells', 'Cells'], ['formulas', 'Formulas'], ['merges', 'Merged ranges'], ['conditionalFormats', 'Conditional formats'], ['validations', 'Validations'], ['names', 'Names'], ['charts', 'Charts'], ['comments', 'Comments'], ['frozenPanes', 'Frozen panes']],
  },
  {
    title: 'Presentations',
    match: /\.pptx$/,
    counts: [['slides', 'Slides'], ['tables', 'Tables'], ['pictures', 'Pictures'], ['charts', 'Charts'], ['notes', 'Slides with notes']],
  },
];
const files = [...new Set(backends.flatMap((b) => Object.keys(fidelity[b]?.files ?? {})))].sort();
for (const family of families) {
  const mine = files.filter((f) => family.match.test(f));
  if (!mine.length) continue;
  const heads = ['Format kept', 'Text identical', ...family.counts.map(([, label]) => label), ...(family.pixels ? ['Page 1 pixels changed'] : [])];
  lines.push('', `### ${family.title}`, '', `| File | Backend | ${heads.join(' | ')} |`, `| --- | --- | ${heads.map(() => '---').join(' | ')} |`);
  for (const file of mine) {
    for (const b of backends) {
      const r = fidelity[b]?.files?.[file];
      if (!r) {
        lines.push(`| ${file} | ${b} | ${heads.map(() => '–').join(' | ')} |`);
        continue;
      }
      const pair = (k) => (r.before[k] === r.after[k] ? fmt(r.after[k]) : `**${fmt(r.before[k])} → ${fmt(r.after[k])}**`);
      const cells = [r.formatKept ? 'yes' : '**no**', r.textIdentical ? 'yes' : '**no**', ...family.counts.map(([k]) => pair(k)), ...(family.pixels ? [pixels(render?.[file]?.[b])] : [])];
      lines.push(`| ${file} | ${b} | ${cells.join(' | ')} |`);
    }
  }
}
lines.push(
  '',
  'Each round trip opens the file, adds one word (at the end of a document, in an empty cell of a workbook, on the first slide of a deck) and saves, so a few changed pixels are expected; the added word is left out of what is compared. Page renders all come from one renderer, Collabora\'s convert-to, so the comparison measures each backend\'s saved file, not its renderer.',
);
console.log(lines.join('\n'));
