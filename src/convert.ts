// /cool/convert-to: what richdocuments calls for thumbnails (PNG) and conversions (PDF), done with
// upstream WordCraft's command line. Off unless the CLI is installed and a self-test passes at
// start, so Nextcloud never asks a server that can't answer.
//
// richdocuments sends multipart/form-data with one file part (lib/Service/RemoteService.php
// convertTo) and wants the converted bytes back.

import { execFile } from 'node:child_process';
import { existsSync } from 'node:fs';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { promisify } from 'node:util';
import { EDITABLE_EXTENSIONS, extensionOf } from './mimetypes.js';

const run = promisify(execFile);

/** What the CLI reads (WordCraft's importers) and what this endpoint produces. */
const INPUTS = new Set(['docx', 'docm', 'dotx', 'doc', 'odt', 'rtf', 'txt', 'md', 'html']);
const OUTPUTS: Record<string, string> = { pdf: 'application/pdf', png: 'image/png', txt: 'text/plain; charset=utf-8' };
const TIMEOUT_MS = 20_000;
const MAX_INPUT_BYTES = 50 * 1024 * 1024;

export class ConvertError extends Error {
  constructor(
    readonly status: number,
    message: string,
  ) {
    super(message);
  }
}

export class Converter {
  available = false;
  private running = 0;
  private readonly queue: Array<() => void> = [];

  constructor(
    private readonly cli: string | null,
    private readonly concurrency = 2,
  ) {}

  static fromEnv(env: NodeJS.ProcessEnv = process.env): Converter {
    const path = env.WORDCRAFT_CLI ?? '/opt/wordcraft/wordcraft-cli';
    return new Converter(existsSync(path) ? path : null);
  }

  /** Convert a tiny document once; conversion is advertised only if this works. */
  async selfTest(sample: Uint8Array): Promise<boolean> {
    if (!this.cli) return (this.available = false);
    try {
      const pdf = await this.convert(sample, 'self-test.docx', 'pdf');
      const png = await this.convert(sample, 'self-test.docx', 'png');
      this.available = pdf.subarray(0, 4).toString() === '%PDF' && png.subarray(1, 4).toString() === 'PNG';
    } catch {
      this.available = false;
    }
    return this.available;
  }

  contentType(format: string): string {
    return OUTPUTS[format] ?? 'application/octet-stream';
  }

  async convert(bytes: Uint8Array, fileName: string, format: string): Promise<Buffer> {
    if (!this.cli) throw new ConvertError(501, 'Conversion is not available');
    if (!Object.hasOwn(OUTPUTS, format)) throw new ConvertError(400, `Can't convert to ${format}`);
    const ext = extensionOf(fileName) || 'docx';
    if (!INPUTS.has(ext) && !Object.hasOwn(EDITABLE_EXTENSIONS, ext)) throw new ConvertError(400, `Can't convert .${ext} files`);
    if (bytes.length > MAX_INPUT_BYTES) throw new ConvertError(413, 'The document is too large to convert');
    await this.slot();
    const dir = await mkdtemp(join(tmpdir(), 'wc-convert-'));
    try {
      const input = join(dir, `in.${ext}`);
      const output = join(dir, `out.${format}`);
      await writeFile(input, bytes);
      // PNG is a thumbnail of the first page; the rest are whole-document conversions.
      const args = format === 'png' ? ['render', input, output, '--page', '1', '--scale', '1'] : ['convert', input, output];
      await run(this.cli, args, { timeout: TIMEOUT_MS, maxBuffer: 1024 * 1024, env: { PATH: process.env.PATH, HOME: dir } });
      return await readFile(output);
    } catch (e) {
      if (e instanceof ConvertError) throw e;
      throw new ConvertError(422, `Conversion failed: ${(e as Error).message.split('\n')[0]}`);
    } finally {
      await rm(dir, { recursive: true, force: true });
      this.release();
    }
  }

  private slot(): Promise<void> {
    if (this.running < this.concurrency) {
      this.running++;
      return Promise.resolve();
    }
    return new Promise((resolve) => this.queue.push(() => (this.running++, resolve())));
  }

  private release(): void {
    this.running--;
    this.queue.shift()?.();
  }
}
