import { chmodSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { afterAll, describe, expect, it } from 'vitest';
import { ConvertError, Converter } from '../../src/convert.js';
import { docx } from './fixtures.js';

// A stand-in CLI: writes a minimal PDF or PNG for `convert`/`render`, records its arguments.
const dir = mkdtempSync(join(tmpdir(), 'wc-cli-'));
const fake = join(dir, 'wordcraft-cli');
writeFileSync(
  fake,
  `#!/usr/bin/env node
const fs = require('node:fs');
const [cmd, input, output] = process.argv.slice(2);
fs.appendFileSync(${JSON.stringify(join(dir, 'calls.log'))}, process.argv.slice(2).join(' ') + '\\n');
if (!fs.existsSync(input)) process.exit(2);
if (cmd === 'render') fs.writeFileSync(output, Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a]));
else if (cmd === 'convert') fs.writeFileSync(output, '%PDF-1.7\\n');
else process.exit(1);
`,
);
chmodSync(fake, 0o755);
afterAll(() => rmSync(dir, { recursive: true, force: true }));

describe('Converter', () => {
  it('is available only when the self-test produces a real PDF and PNG', async () => {
    const c = new Converter(fake);
    expect(await c.selfTest(await docx())).toBe(true);
    expect(await new Converter(null).selfTest(await docx())).toBe(false);
  });

  it('renders the first page at scale 1 for PNG, converts for PDF', async () => {
    const c = new Converter(fake);
    expect((await c.convert(await docx(), 'a.docx', 'png')).subarray(1, 4).toString()).toBe('PNG');
    expect((await c.convert(await docx(), 'a.odt', 'pdf')).subarray(0, 4).toString()).toBe('%PDF');
    const calls = (await import('node:fs')).readFileSync(join(dir, 'calls.log'), 'utf8');
    expect(calls).toMatch(/render \S+in\.docx \S+out\.png --page 1 --scale 1/);
    expect(calls).toMatch(/convert \S+in\.odt \S+out\.pdf/);
  });

  it('refuses inputs and outputs it has no converter for', async () => {
    const c = new Converter(fake);
    await expect(c.convert(await docx(), 'sheet.xlsx', 'png')).rejects.toMatchObject({ status: 400 });
    await expect(c.convert(await docx(), 'a.docx', 'exe')).rejects.toMatchObject({ status: 400 });
    await expect(new Converter(null).convert(await docx(), 'a.docx', 'pdf')).rejects.toBeInstanceOf(ConvertError);
  });
});
