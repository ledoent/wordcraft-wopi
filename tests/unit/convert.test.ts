import { chmodSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { afterAll, beforeEach, describe, expect, it } from 'vitest';
import { ConvertError, Converter } from '../../src/convert.js';
import { docx, pptx } from './fixtures.js';

// Stand-in CLIs: they write a minimal PDF or PNG for `convert`/`render`, DeckCraft's writes a
// sample deck for `run --sample --save`, and both record their arguments.
const dir = mkdtempSync(join(tmpdir(), 'wc-cli-'));
const log = join(dir, 'calls.log');
function fakeCli(name: string, body = ''): string {
  const path = join(dir, name);
  writeFileSync(
    path,
    `#!/usr/bin/env node
const fs = require('node:fs');
const args = process.argv.slice(2);
fs.appendFileSync(${JSON.stringify(log)}, ${JSON.stringify(name)} + ' ' + args.join(' ') + '\\n');
${body}
const [cmd, input, output] = args;
if (cmd === 'run' && args.includes('--sample')) { fs.writeFileSync(args[args.indexOf('--save') + 1], 'PK sample deck'); process.exit(0); }
if (!fs.existsSync(input)) process.exit(2);
if (cmd === 'render') fs.writeFileSync(output, Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a]));
else if (cmd === 'convert') fs.writeFileSync(output, '%PDF-1.7\\n');
else process.exit(1);
`,
  );
  chmodSync(path, 0o755);
  return path;
}
const wordcraft = fakeCli('wordcraft-cli');
const deckcraft = fakeCli('deckcraft-cli');
const broken = fakeCli('broken-cli', 'process.exit(3);');
// Runs, and makes its sample deck and a PDF, but its "PNG" isn't one.
const noPng = fakeCli('nopng-cli', "if (args[0] === 'render') { fs.writeFileSync(args[2], 'not an image'); process.exit(0); }");
const calls = () => readFileSync(log, 'utf8');
beforeEach(() => writeFileSync(log, ''));
afterAll(() => rmSync(dir, { recursive: true, force: true }));

describe('Converter', () => {
  it('uses each tool only once its self-test makes a real PDF and PNG', async () => {
    const both = new Converter({ wordcraft, deckcraft });
    expect(await both.selfTest(await docx())).toBe(true);
    expect(both.tools.sort()).toEqual(['deckcraft', 'wordcraft']);
    expect(calls()).toMatch(/deckcraft-cli run --sample --save \S+sample\.pptx/);
    const halfBroken = new Converter({ wordcraft, deckcraft: broken });
    expect(await halfBroken.selfTest(await docx())).toBe(true);
    expect(halfBroken.tools).toEqual(['wordcraft']);
    const badPng = new Converter({ wordcraft, deckcraft: noPng });
    await badPng.selfTest(await docx());
    expect(badPng.tools).toEqual(['wordcraft']);
    expect(await new Converter({ wordcraft: null, deckcraft: null }).selfTest(await docx())).toBe(false);
  });

  it('renders the first page or slide at scale 1 for PNG, converts for PDF, each with its own tool', async () => {
    const c = new Converter({ wordcraft, deckcraft });
    await c.selfTest(await docx());
    writeFileSync(log, '');
    expect((await c.convert(await docx(), 'a.docx', 'png')).subarray(1, 4).toString()).toBe('PNG');
    expect((await c.convert(await docx(), 'a.odt', 'pdf')).subarray(0, 4).toString()).toBe('%PDF');
    expect((await c.convert(await pptx(), 'deck.pptx', 'png')).subarray(1, 4).toString()).toBe('PNG');
    expect((await c.convert(await pptx(), 'deck.pptx', 'pdf')).subarray(0, 4).toString()).toBe('%PDF');
    expect(calls()).toMatch(/wordcraft-cli render \S+in\.docx \S+out\.png --page 1 --scale 1/);
    expect(calls()).toMatch(/wordcraft-cli convert \S+in\.odt \S+out\.pdf/);
    expect(calls()).toMatch(/deckcraft-cli render \S+in\.pptx \S+out\.png --slide 0 --scale 1/);
    expect(calls()).toMatch(/deckcraft-cli convert \S+in\.pptx \S+out\.pdf/);
  });

  it('refuses what no working tool reads (spreadsheets always), and outputs it has no converter for', async () => {
    const c = new Converter({ wordcraft, deckcraft: broken });
    await c.selfTest(await docx());
    await expect(c.convert(await docx(), 'sheet.xlsx', 'png')).rejects.toMatchObject({ status: 400 });
    await expect(c.convert(await pptx(), 'deck.pptx', 'png')).rejects.toMatchObject({ status: 400 });
    await expect(c.convert(await docx(), 'a.docx', 'exe')).rejects.toMatchObject({ status: 400 });
    await expect(new Converter({}).convert(await docx(), 'a.docx', 'pdf')).rejects.toBeInstanceOf(ConvertError);
  });
});
