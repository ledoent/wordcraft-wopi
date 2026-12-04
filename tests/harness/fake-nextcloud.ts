// A stand-in for Nextcloud + richdocuments, for fast browser tests of the shim without the
// compose stack: the WOPI endpoints richdocuments 12.0.2 serves (with its proof-key check and
// its 409 on a stale X-COOL-WOPI-Timestamp), and a page that frames the editor the way
// richdocuments' Office.vue does (hidden form POST, postMessage protocol). The real thing is
// tested by tests/e2e against compose; this keeps the editor integration testable anywhere.
//
//   FAKE_NC_PORT=9800 OFFICE_INTERNAL=http://127.0.0.1:9980 OFFICE_PUBLIC=http://localhost:9990 tsx tests/harness/fake-nextcloud.ts

import { randomBytes } from 'node:crypto';
import { createServer, type IncomingMessage, type ServerResponse } from 'node:http';
import { verifyProof } from '../../src/proof.js';

const PORT = Number(process.env.FAKE_NC_PORT ?? 9800);
const ORIGIN = `http://127.0.0.1:${PORT}`;
const OFFICE_INTERNAL = process.env.OFFICE_INTERNAL ?? 'http://127.0.0.1:9980';

interface StoredFile {
  id: string;
  name: string;
  bytes: Buffer;
  mtimeUs: number;
}
interface Token {
  fileId: string;
  user: string;
  name: string;
  canWrite: boolean;
  anonymous: boolean;
  hideDownload: boolean;
}

const files = new Map<string, StoredFile>();
const tokens = new Map<string, Token>();
const log: Array<{ method: string; path: string; override?: string; status: number; proof: 'valid' | 'invalid' | 'none'; timestamp?: string; autosave?: string }> = [];
let nextId = 100;
let proofKey: { modulus: string; exponent: string; oldmodulus: string; oldexponent: string } | null = null;
let clockUs = Date.parse('2026-11-30T10:00:00Z') * 1000;

/** richdocuments' Helper::toISO8601: microseconds, UTC, "Z". */
function iso(us: number): string {
  const d = new Date(Math.floor(us / 1000));
  return `${d.toISOString().slice(0, 19)}.${String(us % 1_000_000).padStart(6, '0')}Z`;
}
const touch = () => (clockUs += 1_000_123);

async function loadProofKey(): Promise<void> {
  const xml = await (await fetch(`${OFFICE_INTERNAL}/hosting/discovery`)).text();
  const attr = (n: string) => new RegExp(`\\b${n}="([^"]+)"`).exec(xml)?.[1] ?? '';
  proofKey = { modulus: attr('modulus'), exponent: attr('exponent'), oldmodulus: attr('oldmodulus'), oldexponent: attr('oldexponent') };
}

const body = (req: IncomingMessage) =>
  new Promise<Buffer>((resolve) => {
    const chunks: Buffer[] = [];
    req.on('data', (c: Buffer) => chunks.push(c));
    req.on('end', () => resolve(Buffer.concat(chunks)));
  });

function json(res: ServerResponse, status: number, value: unknown): void {
  res.writeHead(status, { 'Content-Type': 'application/json' });
  res.end(JSON.stringify(value));
}

function openPage(token: string, fileId: string, officePublic: string, readonly: boolean): string {
  const wopiSrc = `${ORIGIN}/index.php/apps/richdocuments/wopi/files/${fileId}_ocfake`;
  // Office.vue asks for the version history button except on a public share page.
  const history = tokens.get(token)?.anonymous ? '' : '&revisionhistory=1';
  const action = `${officePublic}/browser/wc/${process.env.UNSUPPORTED === fileId ? 'unsupported' : 'edit'}?WOPISrc=${encodeURIComponent(wopiSrc)}&lang=en&closebutton=1${history}${readonly ? '&permission=readonly' : ''}`;
  // Office.vue: a hidden form POSTs the token into the iframe; messages are JSON strings.
  return `<!DOCTYPE html><html><head><meta charset="utf-8"><title>fake nextcloud</title>
<style>html,body{margin:0;height:100%}iframe{border:0;width:100%;height:100%}</style></head><body>
<form id="f" method="post" target="office" action="${action}">
<input type="hidden" name="access_token" value="${token}">
<input type="hidden" name="access_token_ttl" value="${Date.now() + 3600_000}">
<input type="hidden" name="ui_defaults" value="UIMode=notebookbar;">
<input type="hidden" name="theme" value="nextcloud">
</form>
<iframe name="office" allow="clipboard-read *; clipboard-write *" allowfullscreen></iframe>
<script>
window.__nc = [];
const office = new URL(${JSON.stringify(officePublic)}).origin;
window.addEventListener('message', (e) => {
  if (e.origin !== office) return;
  let m; try { m = JSON.parse(e.data); } catch { return; }
  if (!m.Values || typeof m.Values !== 'object') return; // richdocuments drops these
  window.__nc.push(m);
  if (m.MessageId === 'App_LoadingStatus' && m.Values.Status === 'Document_Loaded') {
    document.querySelector('iframe').contentWindow.postMessage(JSON.stringify({ MessageId: 'Host_PostmessageReady', Values: {} }), office);
  }
  if (m.MessageId === 'App_VersionRestore' && m.Values.Status === 'Pre_Restore_Ack') window.__restoreAcked = true;
});
window.__send = (id, values) => document.querySelector('iframe').contentWindow.postMessage(JSON.stringify({ MessageId: id, Values: values || {} }), office);
document.getElementById('f').submit();
</script></body></html>`;
}

const server = createServer(async (req, res) => {
  const url = new URL(req.url!, ORIGIN);
  const path = url.pathname;

  // ---- test control
  if (path === '/test/files' && req.method === 'POST') {
    const { name, base64, id } = JSON.parse((await body(req)).toString()) as { name: string; base64: string; id?: string };
    const fileId = id ?? String(nextId++);
    files.set(fileId, { id: fileId, name, bytes: Buffer.from(base64, 'base64'), mtimeUs: touch() });
    return json(res, 200, { id: fileId });
  }
  let m = /^\/test\/files\/(\w+)$/.exec(path);
  if (m && req.method === 'GET') {
    const f = files.get(m[1]!);
    if (!f) return json(res, 404, {});
    return json(res, 200, { name: f.name, base64: f.bytes.toString('base64'), mtime: iso(f.mtimeUs) });
  }
  if (m && req.method === 'PUT') {
    const f = files.get(m[1]!)!;
    f.bytes = await body(req);
    f.mtimeUs = touch();
    return json(res, 200, { mtime: iso(f.mtimeUs) });
  }
  if (path === '/test/tokens' && req.method === 'POST') {
    const t = JSON.parse((await body(req)).toString()) as Partial<Token> & { fileId: string };
    const token = randomBytes(16).toString('hex');
    tokens.set(token, { user: 'alice', name: 'Alice', canWrite: true, anonymous: false, hideDownload: false, ...t });
    return json(res, 200, { token });
  }
  if (path === '/test/log') return json(res, 200, log);
  if (path === '/open.html') {
    res.writeHead(200, { 'Content-Type': 'text/html' });
    return res.end(openPage(url.searchParams.get('token')!, url.searchParams.get('file')!, url.searchParams.get('office') ?? 'http://localhost:9990', url.searchParams.has('readonly')));
  }

  // ---- WOPI (richdocuments lib/Controller/WopiController.php)
  m = /^\/index\.php\/apps\/richdocuments\/wopi\/files\/([\w-]+)(\/contents)?$/.exec(path);
  if (!m) return json(res, 404, {});
  const [fileId] = m[1]!.split('_') as [string];
  const contents = Boolean(m[2]);
  const token = url.searchParams.get('access_token') ?? '';
  const record = (status: number, proof: 'valid' | 'invalid' | 'none') =>
    log.push({
      method: req.method!,
      path,
      override: req.headers['x-wopi-override'] as string | undefined,
      status,
      proof,
      timestamp: req.headers['x-cool-wopi-timestamp'] as string | undefined,
      autosave: req.headers['x-cool-wopi-isautosave'] as string | undefined,
    });

  // WOPIMiddleware: with a proof key in discovery, every request must prove itself.
  if (!proofKey) await loadProofKey();
  const proofHeader = req.headers['x-wopi-proof'] as string | undefined;
  let proof: 'valid' | 'invalid' | 'none' = 'none';
  if (proofHeader) {
    const ok = verifyProof(proofKey!, {
      accessToken: token,
      url: `${ORIGIN}${req.url}`,
      timestamp: BigInt(String(req.headers['x-wopi-timestamp'] ?? '0')),
      proof: proofHeader,
      proofOld: String(req.headers['x-wopi-proofold'] ?? ''),
    });
    proof = ok ? 'valid' : 'invalid';
  }
  if (proof !== 'valid') {
    record(500, proof);
    return json(res, 500, { message: 'Invalid WOPI proof' });
  }
  const t = tokens.get(token);
  const f = files.get(fileId);
  if (!t || !f || t.fileId !== fileId) {
    record(403, proof);
    return json(res, 403, {});
  }

  if (!contents && req.method === 'GET') {
    record(200, proof);
    return json(res, 200, {
      BaseFileName: f.name,
      Size: f.bytes.length,
      Version: '0',
      UserId: t.anonymous ? `Guest-${randomBytes(4).toString('hex')}` : t.user,
      UserFriendlyName: t.name,
      UserCanWrite: t.canWrite,
      PostMessageOrigin: `${ORIGIN}/`,
      LastModifiedTime: iso(f.mtimeUs),
      IsAnonymousUser: t.anonymous,
      DisableExport: t.hideDownload,
      HideExportOption: t.hideDownload,
      // WopiController: not on a public share, not for an old version.
      EnableShare: !t.anonymous,
    });
  }
  if (contents && req.method === 'GET') {
    record(200, proof);
    res.writeHead(200, { 'Content-Type': 'application/octet-stream' });
    return res.end(f.bytes);
  }
  if (req.method === 'POST') {
    if (!t.canWrite) {
      record(403, proof);
      return json(res, 403, {});
    }
    const override = req.headers['x-wopi-override'];
    const data = await body(req);
    if (override === 'PUT_RELATIVE') {
      const id = String(nextId++);
      files.set(id, { id, name: String(req.headers['x-wopi-suggestedtarget']), bytes: data, mtimeUs: touch() });
      record(200, proof);
      return json(res, 200, { Name: String(req.headers['x-wopi-suggestedtarget']), Url: `${ORIGIN}/index.php/apps/richdocuments/wopi/files/${id}` });
    }
    const stamp = req.headers['x-cool-wopi-timestamp'] as string | undefined;
    if (stamp && stamp !== iso(f.mtimeUs)) {
      record(409, proof);
      return json(res, 409, { COOLStatusCode: 1010 });
    }
    f.bytes = data;
    f.mtimeUs = touch();
    record(200, proof);
    return json(res, 200, { LastModifiedTime: iso(f.mtimeUs) });
  }
  record(405, proof);
  json(res, 405, {});
});

server.listen(PORT, '127.0.0.1', () => console.log(`fake nextcloud on ${ORIGIN}`));
