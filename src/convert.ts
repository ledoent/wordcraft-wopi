// /cool/convert-to: what richdocuments calls for thumbnails (PNG) and conversions (PDF), done with
// the upstream editors' command-line tools: WordCraft's for documents, DeckCraft's for
// presentations. (GridCraft's draws no images, so spreadsheets get Nextcloud's icon.) Each tool is
// used only if it is installed and its self-test passes at start, so Nextcloud never asks a server
// that can't answer.
//
// richdocuments sends multipart/form-data with one file part (lib/Service/RemoteService.php
// convertTo) and wants the converted bytes back.

import { execFile } from 'node:child_process';
import { existsSync } from 'node:fs';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { promisify } from 'node:util';
import { extensionOf } from './mimetypes.js';

const run = promisify(execFile);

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

type ToolName = 'wordcraft' | 'deckcraft';

/** Each tool: what it reads (its importers), and its arguments for a PNG of the first page or
 * slide. Both convert a whole file with `convert <input> <output>`. */
const TOOLS: Record<ToolName, { inputs: ReadonlySet<string>; render: (input: string, output: string) => string[] }> = {
  wordcraft: {
    inputs: new Set(['docx', 'docm', 'dotx', 'doc', 'odt', 'rtf', 'txt', 'md', 'html']),
    render: (input, output) => ['render', input, output, '--page', '1', '--scale', '1'],
  },
  deckcraft: {
    inputs: new Set(['pptx', 'potx', 'ppsx']),
    render: (input, output) => ['render', input, output, '--slide', '0', '--scale', '1'],
  },
};
const NAMES = Object.keys(TOOLS) as ToolName[];

export class Converter {
  /** Tools that passed their self-test. */
  private readonly ready = new Set<ToolName>();
  private running = 0;
  private readonly queue: Array<() => void> = [];

  constructor(
    private readonly paths: Partial<Record<ToolName, string | null>>,
    private readonly concurrency = 2,
  ) {}

  static fromEnv(env: NodeJS.ProcessEnv = process.env): Converter {
    const found = (path: string) => (existsSync(path) ? path : null);
    return new Converter({
      wordcraft: found(env.WORDCRAFT_CLI ?? '/opt/wordcraft/wordcraft-cli'),
      deckcraft: found(env.DECKCRAFT_CLI ?? '/opt/deckcraft/deckcraft-cli'),
    });
  }

  /** Whether any tool works: what capabilities advertise as `convert-to.available`. */
  get available(): boolean {
    return this.ready.size > 0;
  }

  /** Which tools passed their self-test. */
  get tools(): ToolName[] {
    return NAMES.filter((name) => this.ready.has(name));
  }

  /** Convert a small file with each installed tool, to PDF and to PNG; only tools that manage
   * both are used. WordCraft converts `sampleDocx`; DeckCraft writes its own sample deck. The tools
   * are tested at once, so a slow one holds start-up up no longer than its own timeouts. */
  async selfTest(sampleDocx: Uint8Array): Promise<boolean> {
    this.ready.clear();
    const samples: Record<ToolName, () => Promise<{ bytes: Uint8Array; ext: string }>> = {
      wordcraft: async () => ({ bytes: sampleDocx, ext: 'docx' }),
      deckcraft: () =>
        this.withDir(async (dir) => {
          await this.exec('deckcraft', ['run', '--sample', '--save', join(dir, 'sample.pptx')], dir);
          return { bytes: await readFile(join(dir, 'sample.pptx')), ext: 'pptx' };
        }),
    };
    await Promise.all(
      NAMES.filter((name) => this.paths[name]).map(async (name) => {
        try {
          const sample = await samples[name]();
          const pdf = await this.runTool(name, sample.bytes, sample.ext, 'pdf');
          const png = await this.runTool(name, sample.bytes, sample.ext, 'png');
          if (pdf.subarray(0, 4).toString() === '%PDF' && png.subarray(1, 4).toString() === 'PNG') this.ready.add(name);
        } catch {
          // Not usable: files it would have converted get Nextcloud's icon.
        }
      }),
    );
    return this.available;
  }

  contentType(format: string): string {
    return OUTPUTS[format] ?? 'application/octet-stream';
  }

  async convert(bytes: Uint8Array, fileName: string, format: string): Promise<Buffer> {
    if (!this.available) throw new ConvertError(501, 'Conversion is not available');
    if (!Object.hasOwn(OUTPUTS, format)) throw new ConvertError(400, `Can't convert to ${format}`);
    const ext = extensionOf(fileName) || 'docx';
    const tool = this.tools.find((t) => TOOLS[t].inputs.has(ext));
    if (!tool) throw new ConvertError(400, `Can't convert .${ext} files`);
    return this.runTool(tool, bytes, ext, format);
  }

  /** Convert `bytes` (a .`ext` file, ext already checked) to `format` with tool `name`. */
  private async runTool(name: ToolName, bytes: Uint8Array, ext: string, format: string): Promise<Buffer> {
    if (bytes.length > MAX_INPUT_BYTES) throw new ConvertError(413, 'The document is too large to convert');
    await this.slot();
    try {
      return await this.withDir(async (dir) => {
        const input = join(dir, `in.${ext}`);
        const output = join(dir, `out.${format}`);
        await writeFile(input, bytes);
        // PNG is a thumbnail of the first page or slide; the rest are whole-file conversions.
        await this.exec(name, format === 'png' ? TOOLS[name].render(input, output) : ['convert', input, output], dir);
        return await readFile(output);
      });
    } catch (e) {
      if (e instanceof ConvertError) throw e;
      throw new ConvertError(422, `Conversion failed: ${(e as Error).message.split('\n')[0]}`);
    } finally {
      this.release();
    }
  }

  /** Run tool `name` with `dir` as its home, killed outright if it overruns: a tool that ignored a
   * gentler signal would keep its conversion slot for good. */
  private exec(name: ToolName, args: string[], dir: string) {
    return run(this.paths[name]!, args, { timeout: TIMEOUT_MS, killSignal: 'SIGKILL', maxBuffer: 1024 * 1024, env: { PATH: process.env.PATH, HOME: dir } });
  }

  private async withDir<T>(fn: (dir: string) => Promise<T>): Promise<T> {
    const dir = await mkdtemp(join(tmpdir(), 'wc-convert-'));
    try {
      return await fn(dir);
    } finally {
      await rm(dir, { recursive: true, force: true });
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
