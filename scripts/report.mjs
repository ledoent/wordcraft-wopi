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

const lines = [];
lines.push('## Server footprint (office container)', '');
lines.push('| Scenario | Collabora memory avg / max | WordCraft memory avg / max | Collabora CPU avg / max | WordCraft CPU avg / max |', '| --- | --- | --- | --- | --- |');
for (const [key, label] of [['idle', 'Idle'], ['oneEditor', 'One editor'], ['fiveEditorsOneDoc', 'Five editors, one document'], ['fiveDocs', 'Five documents']]) {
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
for (const [key, label] of [['oneEditor', 'One editor'], ['fiveEditorsOneDoc', 'Five editors, one document'], ['fiveDocs', 'Five documents']]) {
  for (const [measure, show] of measures) lines.push(`| ${label} | ${measure} | ${show(bench.collabora?.scenarios?.[key])} | ${show(bench.wordcraft?.scenarios?.[key])} |`);
}
lines.push('', '## Round-trip fidelity', '');
lines.push('| Document | Backend | Format kept | Text identical | Paragraphs | Headings | List items | Tables | Pictures | Comments | Tracked changes | Bold runs | Page 1 pixels changed |', '| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |');
const files = new Set(backends.flatMap((b) => Object.keys(fidelity[b]?.files ?? {})));
for (const file of [...files].sort()) {
  for (const b of backends) {
    const r = fidelity[b]?.files?.[file];
    if (!r) {
      lines.push(`| ${file} | ${b} | – | – | | | | | | | | | |`);
      continue;
    }
    const pair = (k) => (r.before[k] === r.after[k] ? fmt(r.after[k]) : `**${fmt(r.before[k])} → ${fmt(r.after[k])}**`);
    lines.push(`| ${file} | ${b} | ${r.formatKept ? 'yes' : '**no**'} | ${r.textIdentical ? 'yes' : '**no**'} | ${pair('paragraphs')} | ${pair('headings')} | ${pair('listItems')} | ${pair('tables')} | ${pair('pictures')} | ${pair('comments')} | ${pair('trackedChanges')} | ${pair('boldRuns')} | ${pixels(render?.[file]?.[b])} |`);
  }
}
lines.push('', 'Each round trip opens the document, types one word at the end and saves, so a few changed pixels are expected. Page renders all come from one renderer, Collabora\'s convert-to, so the comparison measures each backend\'s saved file, not its renderer.');
console.log(lines.join('\n'));
