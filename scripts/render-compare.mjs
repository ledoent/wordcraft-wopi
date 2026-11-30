#!/usr/bin/env node
// Render page 1 of every corpus document and of each backend's round-tripped copy with ONE
// renderer (a stand-alone Collabora's /cool/convert-to/png), and measure how many pixels differ.
//   node scripts/render-compare.mjs <corpus> <out> <fidelity-dir>...   (Collabora on :9980)
import { mkdirSync, readFileSync, readdirSync, writeFileSync, existsSync } from 'node:fs';
import { basename, join } from 'node:path';
import pixelmatch from 'pixelmatch';
import { PNG } from 'pngjs';

const [corpus, out, ...fidelityDirs] = process.argv.slice(2);
const RENDERER = process.env.RENDERER ?? 'http://127.0.0.1:9980';
mkdirSync(out, { recursive: true });

async function render(path) {
  const form = new FormData();
  form.append('data', new Blob([readFileSync(path)]), basename(path));
  const res = await fetch(`${RENDERER}/cool/convert-to/png`, { method: 'POST', body: form });
  if (!res.ok) throw new Error(`render ${path}: HTTP ${res.status}`);
  return PNG.sync.read(Buffer.from(await res.arrayBuffer()));
}

/** Crop both to the common size (renders of the same page size match). */
function common(a, b) {
  const width = Math.min(a.width, b.width);
  const height = Math.min(a.height, b.height);
  const crop = (img) => {
    const o = new PNG({ width, height });
    for (let y = 0; y < height; y++) img.data.copy(o.data, y * width * 4, y * img.width * 4, y * img.width * 4 + width * 4);
    return o;
  };
  return [crop(a), crop(b), width, height, a.width !== b.width || a.height !== b.height];
}

const backendOf = (dir) => basename(dir).replace(/^fidelity-/, '');
const results = {};
for (const file of readdirSync(corpus).filter((f) => /\.(docx|odt)$/.test(f)).sort()) {
  results[file] = {};
  let original;
  try {
    original = await render(join(corpus, file));
  } catch (e) {
    // Record it and carry on: one page the renderer can't draw mustn't cost the whole report.
    for (const dir of fidelityDirs) results[file][backendOf(dir)] = { error: `original: ${e.message ?? e}` };
    continue;
  }
  writeFileSync(join(out, `${file}.original.png`), PNG.sync.write(original));
  for (const dir of fidelityDirs) {
    const backend = backendOf(dir);
    const path = join(dir, file);
    if (!existsSync(path)) {
      results[file][backend] = { error: 'not round-tripped' };
      continue;
    }
    try {
      const rt = await render(path);
      writeFileSync(join(out, `${file}.${backend}.png`), PNG.sync.write(rt));
      const [a, b, width, height, sizeChanged] = common(original, rt);
      const diff = new PNG({ width, height });
      const changed = pixelmatch(a.data, b.data, diff.data, width, height, { threshold: 0.1 });
      writeFileSync(join(out, `${file}.${backend}.diff.png`), PNG.sync.write(diff));
      results[file][backend] = { changedPixels: changed, changedPct: Math.round((changed / (width * height)) * 10000) / 100, sizeChanged };
    } catch (e) {
      results[file][backend] = { error: String(e.message ?? e) };
    }
  }
}
writeFileSync(join(out, 'render-compare.json'), JSON.stringify(results, null, 2));
console.log(JSON.stringify(results, null, 2));
