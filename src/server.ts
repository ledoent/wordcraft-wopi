// Two listeners, as the plan lays out:
//   internal :9980  what Nextcloud calls (richdocuments' wopi_url): discovery, capabilities, metrics
//                   and /cool/convert-to. Never routed by the public Ingress.
//   public   :9990  what browsers reach (richdocuments' public_wopi_url): the editor host page, the
//                   editor's static files, the session API and the relay WebSocket.

import { createHash, randomBytes } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import formbody from '@fastify/formbody';
import multipart from '@fastify/multipart';
import fastifyStatic from '@fastify/static';
import Fastify, { type FastifyInstance, type FastifyReply } from 'fastify';
import { createRelay, type Relay } from 'craft-collab-embed/relay/server.mjs';
import { loadConfig, type Config } from './config.js';
import { ConvertError, Converter } from './convert.js';
import { EventHub } from './events.js';
import { APPS, editableList, extensionOf, unsupportedMessage, type App } from './mimetypes.js';
import { Office, OpenRefused, type SaveReason } from './office.js';
import { capabilities, discoveryXml, hostPage, type HostConfig } from './pages.js';
import { ProofKeys } from './proof.js';
import { State, type Session } from './state.js';
import { WopiClient, WopiError } from './wopi-client.js';

const VERSION: string = JSON.parse(readFileSync(new URL('../package.json', import.meta.url), 'utf8')).version;
const MAX_DOCUMENT_BYTES = 100 * 1024 * 1024;

export interface Shim {
  internal: FastifyInstance;
  public: FastifyInstance;
  office: Office;
  relay: Relay;
  state: State;
  close(): Promise<void>;
}

function serverId(dataDir: string): string {
  const file = join(dataDir, 'state', 'server-id');
  if (existsSync(file)) return readFileSync(file, 'utf8').trim();
  mkdirSync(join(dataDir, 'state'), { recursive: true, mode: 0o700 });
  const id = randomBytes(8).toString('hex');
  writeFileSync(file, id, { mode: 0o600 });
  return id;
}

/** A one-paragraph .docx, stored (uncompressed) so no zip library is needed: the converter's self-test. */
function selfTestDocx(): Uint8Array {
  const files: Array<[string, string]> = [
    ['[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'],
    ['_rels/.rels', '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'],
    ['word/document.xml', '<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>WordCraft self-test</w:t></w:r></w:p></w:body></w:document>'],
  ];
  return storedZip(files);
}

/** A zip with every entry stored (method 0). */
function storedZip(files: Array<[string, string]>): Uint8Array {
  const crcTable = Array.from({ length: 256 }, (_, n) => {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    return c >>> 0;
  });
  const crc32 = (b: Buffer) => {
    let c = 0xffffffff;
    for (const x of b) c = crcTable[(c ^ x) & 0xff]! ^ (c >>> 8);
    return (c ^ 0xffffffff) >>> 0;
  };
  const locals: Buffer[] = [];
  const centrals: Buffer[] = [];
  let offset = 0;
  for (const [name, text] of files) {
    const data = Buffer.from(text, 'utf8');
    const n = Buffer.from(name, 'utf8');
    const crc = crc32(data);
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(data.length, 18);
    local.writeUInt32LE(data.length, 22);
    local.writeUInt16LE(n.length, 26);
    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(20, 4);
    central.writeUInt16LE(20, 6);
    central.writeUInt32LE(crc, 16);
    central.writeUInt32LE(data.length, 20);
    central.writeUInt32LE(data.length, 24);
    central.writeUInt16LE(n.length, 28);
    central.writeUInt32LE(offset, 42);
    locals.push(local, n, data);
    centrals.push(central, n);
    offset += 30 + n.length + data.length;
  }
  const cd = Buffer.concat(centrals);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  end.writeUInt16LE(files.length, 8);
  end.writeUInt16LE(files.length, 10);
  end.writeUInt32LE(cd.length, 12);
  end.writeUInt32LE(offset, 16);
  return new Uint8Array(Buffer.concat([...locals, cd, end]));
}

/** sha256 CSP sources for the inline scripts and styles of the editor's index.html. */
function inlineHashes(html: string): { scripts: string[]; styles: string[] } {
  const hash = (s: string) => `'sha256-${createHash('sha256').update(s, 'utf8').digest('base64')}'`;
  const scripts = [...html.matchAll(/<script(?![^>]*\bsrc=)[^>]*>([\s\S]*?)<\/script>/g)].map((m) => hash(m[1]!));
  const styles = [...html.matchAll(/<style[^>]*>([\s\S]*?)<\/style>/g)].map((m) => hash(m[1]!));
  return { scripts, styles };
}

export async function startShim(config: Config = loadConfig()): Promise<Shim> {
  mkdirSync(config.dataDir, { recursive: true, mode: 0o700 });
  const proof = new ProofKeys(config.proofKey, config.proofKeyOld);
  const wopi = new WopiClient(proof, config.allowedWopiHosts);
  const state = new State(config.dataDir, config.sessionKey);
  const events = new EventHub();
  const id = serverId(config.dataDir);

  const internal = Fastify({ logger: { level: process.env.LOG_LEVEL ?? 'info' }, trustProxy: false });
  const pub = Fastify({ logger: { level: process.env.LOG_LEVEL ?? 'info', redact: ['req.headers.authorization'] }, trustProxy: true, bodyLimit: MAX_DOCUMENT_BYTES });

  const relay = await createRelay({
    secret: config.relaySecret,
    dataDir: join(config.dataDir, 'relay'),
    server: pub.server,
    path: '/relay',
    // Nextcloud keeps the versions; the relay keeps none (and so holds no extra copies).
    limits: { idleSaveMs: config.saveIdleMs, maxSaveDelayMs: config.saveMaxMs, versionRoles: [] },
    onEvent: (e) => {
      if (e.event === 'left') pub.log.debug({ doc: e.doc }, 'relay: someone left');
    },
  });
  // The editors that are installed (pnpm fetch-editor): each in its own folder.
  const apps = new Set<App>(APPS.filter((app) => existsSync(join(config.editorDir, app, 'index.html'))));
  const office = new Office(state, wopi, relay, events, { relaySecret: config.relaySecret, dataDir: config.dataDir, roomGcMs: config.roomGcMs, apps });

  // ------------------------------------------------------------ conversion (internal only)
  const converter = Converter.fromEnv();
  await converter.selfTest(selfTestDocx());
  internal.log.info({ tools: converter.tools }, 'convert-to');
  await internal.register(multipart, { limits: { fileSize: 50 * 1024 * 1024, files: 1 } });
  // richdocuments: POST {wopi_url}/cool/convert-to/{ext}, one file part (lib/Service/RemoteService.php).
  const convertRoute = async (req: import('fastify').FastifyRequest, reply: FastifyReply, format: string) => {
    try {
      if (!converter.available) throw new ConvertError(501, 'Conversion is not available');
      const part = await req.file();
      if (!part) throw new ConvertError(400, 'Send the document as a multipart file');
      const bytes = await part.toBuffer();
      const out = await converter.convert(bytes, part.filename || 'document.docx', format);
      return reply.type(converter.contentType(format)).send(out);
    } catch (e) {
      const status = e instanceof ConvertError ? e.status : 500;
      if (status >= 500) req.log.warn({ err: e }, 'convert-to failed');
      return reply.code(status).send({ error: (e as Error).message });
    }
  };
  internal.post('/cool/convert-to/:format', (req, reply) => convertRoute(req, reply, String((req.params as { format: string }).format).toLowerCase()));

  // ------------------------------------------------------------ discovery (both listeners)
  const discovery = discoveryXml(config.publicUrl, proof.discoveryAttributes(), apps);
  for (const app of [internal, pub]) {
    app.get('/hosting/discovery', async (_req, reply) => reply.type('text/xml; charset=utf-8').header('Cache-Control', 'no-cache').send(discovery));
    app.get('/hosting/capabilities', async (_req, reply) => reply.header('Cache-Control', 'no-cache').send(capabilities(VERSION, id, converter.available)));
    app.get('/healthz', async () => ({ ok: true }));
  }
  internal.get('/metrics', async (_req, reply) => {
    const unsaved = await office.roomsWithUnsavedOps();
    reply.type('text/plain; version=0.0.4');
    return [
      '# HELP wordcraft_wopi_rooms_with_unsaved_ops Rooms nobody is in whose latest edits are not in Nextcloud yet.',
      '# TYPE wordcraft_wopi_rooms_with_unsaved_ops gauge',
      `wordcraft_wopi_rooms_with_unsaved_ops ${unsaved}`,
      '# TYPE wordcraft_wopi_sessions gauge',
      `wordcraft_wopi_sessions ${state.sessions.size}`,
      '',
    ].join('\n');
  });

  // ------------------------------------------------------------ public: pages
  await pub.register(formbody, { bodyLimit: 64 * 1024 });
  pub.addContentTypeParser('application/octet-stream', { parseAs: 'buffer', bodyLimit: MAX_DOCUMENT_BYTES }, (_req, body, done) => done(null, body));
  pub.addHook('onSend', async (_req, reply) => {
    reply.header('X-Content-Type-Options', 'nosniff');
    reply.header('Referrer-Policy', 'no-referrer');
  });

  const wsOrigin = config.publicUrl.replace(/^http/, 'ws');
  const hostCsp = [
    "default-src 'none'",
    "script-src 'self'",
    "style-src 'self'",
    "img-src 'self' data: blob:",
    `connect-src 'self' ${wsOrigin}`,
    "frame-src 'self'",
    "font-src 'self'",
    `frame-ancestors ${config.frameAncestors.join(' ')}`,
    "base-uri 'none'",
    "form-action 'none'",
  ].join('; ');
  const sendHost = (reply: FastifyReply, cfg: HostConfig) =>
    reply.type('text/html; charset=utf-8').header('Cache-Control', 'no-store').header('Content-Security-Policy', hostCsp).send(hostPage(cfg));

  const editConfig = (s: Session): HostConfig => ({
    kind: 'edit',
    sid: s.sid,
    mode: s.mode,
    role: s.role,
    baseFileName: s.baseFileName,
    ext: s.ext,
    app: s.app,
    name: s.name,
    lang: s.lang,
    closeButton: s.closeButton,
    share: Boolean(s.share),
    versions: Boolean(s.versions),
    tokenTtl: s.tokenTtl,
    postMessageOrigin: s.postMessageOrigin,
    relayUrl: `${wsOrigin}/relay`,
    editorSrc: `/browser/wc/editor/${s.app}/`,
    webgl: config.forceWebgl,
  });
  /** Where a failure page posts: the WOPI host when it frames us, else the first allowed one. */
  const fallbackOrigin = (wopiSrc: unknown) => {
    try {
      const origin = new URL(String(wopiSrc)).origin;
      if (config.frameAncestors.includes(origin)) return origin;
    } catch {}
    return config.frameAncestors[0];
  };
  const failureMessage = (e: unknown) => {
    if (e instanceof OpenRefused) return e.message;
    if (e instanceof WopiError) {
      if (e.status === 401 || e.status === 403) return 'Your access to this document expired or was refused. Close it and open it again.';
      return `The document couldn't be opened (${e.message}).`;
    }
    return 'The document couldn\'t be opened.';
  };

  pub.post('/browser/wc/edit', async (req, reply) => {
    const q = req.query as Record<string, string | undefined>;
    const body = (req.body ?? {}) as Record<string, string | undefined>;
    try {
      if (!q.WOPISrc || !body.access_token) throw new WopiError(400, 'missing WOPISrc or access_token');
      const { session } = await office.open({
        wopiSrc: q.WOPISrc,
        accessToken: body.access_token,
        accessTokenTtl: Number(body.access_token_ttl) || 0,
        lang: (q.lang ?? 'en').slice(0, 20),
        readonly: q.permission === 'readonly',
        closeButton: q.closebutton === '1',
        revisionHistory: q.revisionhistory === '1',
      });
      return sendHost(reply, editConfig(session));
    } catch (e) {
      req.log.warn({ err: e }, 'open failed');
      return sendHost(reply, { kind: 'error', message: failureMessage(e), postMessageOrigin: fallbackOrigin(q.WOPISrc) });
    }
  });

  pub.post('/browser/wc/unsupported', async (req, reply) => {
    const q = req.query as Record<string, string | undefined>;
    const body = (req.body ?? {}) as Record<string, string | undefined>;
    let message = `WordCraft opens ${editableList(apps)} files. Download this file to open it in another app.`;
    let origin = fallbackOrigin(q.WOPISrc);
    try {
      const src = wopi.parse(String(q.WOPISrc));
      const info = await wopi.checkFileInfo(src, String(body.access_token));
      message = unsupportedMessage(extensionOf(info.BaseFileName), apps);
      origin = String(info.PostMessageOrigin || origin);
    } catch {}
    return sendHost(reply, { kind: 'unsupported', message, postMessageOrigin: origin });
  });

  pub.get('/browser/wc/reopen/:sid', async (req, reply) => {
    const { sid } = req.params as { sid: string };
    try {
      const { session } = await office.reopen(sid);
      return sendHost(reply, editConfig(session));
    } catch (e) {
      return sendHost(reply, { kind: 'error', message: failureMessage(e), postMessageOrigin: config.frameAncestors[0] });
    }
  });

  // ------------------------------------------------------------ public: static files
  await pub.register(fastifyStatic, { root: config.hostDir, prefix: '/browser/wc/host/', decorateReply: false, cacheControl: false, setHeaders: (reply) => void reply.header('Cache-Control', 'no-cache') });

  // Each installed editor at /browser/wc/editor/<app>/, its index.html with a CSP that allows
  // exactly its own inline script and style blocks.
  if (apps.size === 0) pub.log.warn(`no editors in ${config.editorDir}: run pnpm fetch-editor`);
  for (const app of apps) {
    const dir = join(config.editorDir, app);
    const index = readFileSync(join(dir, 'index.html'), 'utf8');
    const { scripts, styles } = inlineHashes(index);
    const csp = [
      "default-src 'none'",
      `script-src 'self' 'wasm-unsafe-eval' ${scripts.join(' ')}`,
      `style-src 'self' ${styles.join(' ')}`,
      "img-src 'self' data: blob:",
      "connect-src 'self' data: blob:",
      "font-src 'self' data:",
      `frame-ancestors 'self' ${config.frameAncestors.join(' ')}`,
      "base-uri 'none'",
      "form-action 'none'",
    ].join('; ');
    const prefix = `/browser/wc/editor/${app}/`;
    const sendIndex = async (_req: unknown, reply: FastifyReply) => reply.type('text/html; charset=utf-8').header('Cache-Control', 'no-cache').header('Content-Security-Policy', csp).send(index);
    pub.get(prefix, sendIndex);
    pub.get(`${prefix}index.html`, sendIndex);
    await pub.register(fastifyStatic, {
      root: dir,
      prefix,
      decorateReply: false,
      index: false,
      preCompressed: true,
      cacheControl: false,
      setHeaders: (reply, path) => {
        // Hashed names: cache for good. The rest (licences, notes) revalidate.
        reply.header('Cache-Control', /-[0-9a-f]{12,}(_bg)?\.(wasm|js|ico)$/.test(path) ? 'public, max-age=31536000, immutable' : 'no-cache');
        if (path.endsWith('.wasm')) reply.header('Content-Type', 'application/wasm');
      },
    });
  }

  // ------------------------------------------------------------ public: session API
  const apiError = (reply: FastifyReply, e: unknown) => {
    if (e instanceof WopiError) return reply.code(e.status >= 400 && e.status < 600 ? e.status : 502).send({ error: e.message });
    pub.log.error(e);
    return reply.code(500).send({ error: 'Something went wrong' });
  };

  pub.get('/api/session/:sid/contents', async (req, reply) => {
    try {
      const bytes = await office.contents((req.params as { sid: string }).sid);
      return reply.type('application/octet-stream').header('Cache-Control', 'no-store').send(Buffer.from(bytes));
    } catch (e) {
      return apiError(reply, e);
    }
  });

  pub.get('/api/session/:sid/token', async (req, reply) => {
    try {
      const result = office.joinToken((req.params as { sid: string }).sid);
      if ('reload' in result) return reply.code(409).send({ reload: true });
      return reply.header('Cache-Control', 'no-store').send(result);
    } catch (e) {
      return apiError(reply, e);
    }
  });

  pub.post('/api/session/:sid/save', async (req, reply) => {
    try {
      const h = req.headers;
      const body = req.body;
      if (!Buffer.isBuffer(body)) throw new WopiError(415, 'Send the document as application/octet-stream');
      const reason = String(h['x-save-reason'] ?? 'user') as SaveReason;
      const result = await office.save((req.params as { sid: string }).sid, {
        bytes: new Uint8Array(body),
        name: decodeURIComponent(String(h['x-save-name'] ?? '')),
        saveAs: h['x-save-as'] === 'true',
        rev: Number(h['x-save-rev'] ?? 0) || 0,
        reason: ['autosave', 'user', 'close', 'restore'].includes(reason) ? reason : 'user',
        force: h['x-save-force'] === 'true',
      });
      const code = { saved: 200, skipped: 200, 'saved-as': 200, download: 200, conflict: 409, reload: 409, retrying: 503, refused: 403 }[result.status];
      return reply.code(code).send(result);
    } catch (e) {
      return apiError(reply, e);
    }
  });

  pub.post('/api/session/:sid/conflict', async (req, reply) => {
    try {
      const choice = (req.body as { choice?: string } | undefined)?.choice;
      if (choice !== 'overwrite' && choice !== 'reload') throw new WopiError(400, 'choice is overwrite or reload');
      await office.resolveConflict((req.params as { sid: string }).sid, choice);
      return reply.send({ ok: true });
    } catch (e) {
      return apiError(reply, e);
    }
  });

  pub.post('/api/session/:sid/restore', async (req, reply) => {
    try {
      await office.beginRestore((req.params as { sid: string }).sid);
      return reply.send({ ok: true });
    } catch (e) {
      return apiError(reply, e);
    }
  });

  pub.post('/api/session/:sid/token', async (req, reply) => {
    try {
      const body = (req.body ?? {}) as { token?: string; ttl?: number };
      office.refreshToken((req.params as { sid: string }).sid, String(body.token ?? ''), Number(body.ttl) || 0);
      return reply.send({ ok: true });
    } catch (e) {
      return apiError(reply, e);
    }
  });

  pub.get('/api/session/:sid/events', async (req, reply) => {
    const { sid } = req.params as { sid: string };
    if (!state.sessions.has(sid)) return reply.code(404).send({ error: 'No such session' });
    reply.hijack();
    events.attach(sid, reply.raw);
  });

  // ------------------------------------------------------------ housekeeping
  const gc = setInterval(() => void office.collectGarbage().catch((e) => pub.log.error(e)), 3600_000);
  gc.unref();
  void office.retryPending();

  await internal.listen({ port: config.internalPort, host: config.host });
  await pub.listen({ port: config.publicPort, host: config.host });

  return {
    internal,
    public: pub,
    office,
    relay,
    state,
    async close() {
      clearInterval(gc);
      events.closeAll();
      await relay.close();
      state.flush();
      await pub.close();
      await internal.close();
    },
  };
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) {
  const shim = await startShim();
  const stop = async () => {
    await shim.close();
    process.exit(0);
  };
  process.once('SIGTERM', stop);
  process.once('SIGINT', stop);
}
