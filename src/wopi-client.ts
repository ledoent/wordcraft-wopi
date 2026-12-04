// The shim's side of WOPI: every call to Nextcloud is made here, server-side, signed with the
// proof key. Browsers never see a WOPI URL's response and never call Nextcloud's WOPI endpoints.
// Request shapes follow richdocuments 12.0.2 lib/Controller/WopiController.php and what coolwsd
// sends (wsd/wopi/WopiStorage.cpp).

import type { ProofKeys } from './proof.js';
import { encodeUtf7 } from './utf7.js';

export class WopiError extends Error {
  constructor(
    readonly status: number,
    message: string,
    readonly body: string = '',
  ) {
    super(message);
  }
}

/** A parsed WOPISrc: `<origin>/…/wopi/files/{fileId}_{instanceId}[_{version}]`. */
export interface WopiSource {
  /** The WOPISrc as given, without query or fragment. */
  url: string;
  origin: string;
  fileId: string;
  instanceId: string;
  /** '0' for the current file; anything else is an old version opened from the sidebar. */
  version: string;
  /** Room identity: the file on this Nextcloud instance, whichever host name reached it. */
  fileKey: string;
}

export function parseWopiSrc(raw: string, allowedOrigins: readonly string[]): WopiSource {
  let url: URL;
  try {
    url = new URL(raw);
  } catch {
    throw new WopiError(400, 'WOPISrc is not a URL');
  }
  if (url.protocol !== 'https:' && url.protocol !== 'http:') throw new WopiError(400, 'WOPISrc must be http(s)');
  if (url.username || url.password) throw new WopiError(400, 'WOPISrc must not carry credentials');
  if (!allowedOrigins.includes(url.origin)) throw new WopiError(403, `WOPI host ${url.origin} is not allowed`);
  const match = /\/wopi\/files\/([^?#]+)$/.exec(url.pathname);
  if (!match) throw new WopiError(400, 'WOPISrc is not a WOPI file URL');
  const id = decodeURIComponent(match[1]!);
  const parts = id.split('_');
  if (parts.length > 3 || !/^[\w\-/]+$/.test(id)) throw new WopiError(400, 'WOPISrc has an unexpected file id');
  const [fileId, instanceId = '', version = '0'] = parts as [string, string?, string?];
  if (!fileId) throw new WopiError(400, 'WOPISrc has no file id');
  url.search = '';
  url.hash = '';
  return { url: url.href, origin: url.origin, fileId, instanceId, version, fileKey: `${instanceId}:${fileId}` };
}

/** The CheckFileInfo fields the shim reads. */
export interface FileInfo {
  BaseFileName: string;
  Size?: number;
  Version?: string;
  UserId?: string;
  UserFriendlyName?: string;
  UserCanWrite?: boolean;
  UserCanNotWriteRelative?: boolean;
  PostMessageOrigin?: string;
  LastModifiedTime?: string;
  IsAnonymousUser?: boolean;
  SupportsLocks?: boolean;
  DisablePrint?: boolean;
  DisableExport?: boolean;
  DisableCopy?: boolean;
  HideExportOption?: boolean;
  HidePrintOption?: boolean;
  WatermarkText?: string;
  TemplateSource?: string;
  /** richdocuments: the file can be shared from the editor (not for link guests or old versions). */
  EnableShare?: boolean;
  [key: string]: unknown;
}

export interface PutResult {
  status: number;
  /** For 200: Nextcloud's new LastModifiedTime. */
  lastModifiedTime?: string;
  /** For 409: richdocuments' `COOLStatusCode` 1010, the file changed since `timestamp`. */
  conflict?: boolean;
  body?: string;
}

export interface PutOptions {
  /** The LastModifiedTime the content is based on; omitted for a forced save (overwrite). */
  timestamp?: string;
  isModifiedByUser?: boolean;
  isAutosave?: boolean;
  isExitSave?: boolean;
}

const TIMEOUT_MS = 30_000;

export class WopiClient {
  constructor(
    private readonly proof: ProofKeys,
    private readonly allowedOrigins: readonly string[],
    private readonly fetchImpl: typeof fetch = fetch,
  ) {}

  parse(raw: string): WopiSource {
    return parseWopiSrc(raw, this.allowedOrigins);
  }

  /** A signed request to `url`, which must carry `access_token` and be on an allowed origin. */
  private async request(url: string, accessToken: string, init: RequestInit & { headers?: Record<string, string> } = {}): Promise<Response> {
    if (!this.allowedOrigins.includes(new URL(url).origin)) throw new WopiError(403, `WOPI host ${new URL(url).origin} is not allowed`);
    const headers = { ...init.headers, ...this.proof.headers(url, accessToken) };
    try {
      return await this.fetchImpl(url, { ...init, headers, redirect: 'manual', signal: AbortSignal.timeout(TIMEOUT_MS) });
    } catch (e) {
      throw new WopiError(502, `WOPI host unreachable: ${(e as Error).message}`);
    }
  }

  private fileUrl(src: WopiSource, suffix: string, accessToken: string): string {
    return `${src.url}${suffix}?access_token=${encodeURIComponent(accessToken)}`;
  }

  async checkFileInfo(src: WopiSource, accessToken: string): Promise<FileInfo> {
    const res = await this.request(this.fileUrl(src, '', accessToken), accessToken, { headers: { Accept: 'application/json' } });
    if (!res.ok) throw new WopiError(res.status, `CheckFileInfo failed: HTTP ${res.status}`, await res.text().catch(() => ''));
    const info = (await res.json()) as FileInfo;
    if (typeof info.BaseFileName !== 'string' || !info.BaseFileName) throw new WopiError(502, 'CheckFileInfo returned no BaseFileName');
    return info;
  }

  async getFile(src: WopiSource, accessToken: string): Promise<Uint8Array> {
    const res = await this.request(this.fileUrl(src, '/contents', accessToken), accessToken);
    if (!res.ok) throw new WopiError(res.status, `GetFile failed: HTTP ${res.status}`);
    return new Uint8Array(await res.arrayBuffer());
  }

  /** GET a TemplateSource URL (it carries its own access_token). */
  async getTemplate(templateSource: string): Promise<Uint8Array> {
    const token = new URL(templateSource).searchParams.get('access_token');
    if (!token) throw new WopiError(400, 'TemplateSource has no access_token');
    const res = await this.request(templateSource, token);
    if (!res.ok) throw new WopiError(res.status, `GetFile (template) failed: HTTP ${res.status}`);
    return new Uint8Array(await res.arrayBuffer());
  }

  async putFile(src: WopiSource, accessToken: string, bytes: Uint8Array, opts: PutOptions = {}): Promise<PutResult> {
    const headers: Record<string, string> = {
      'X-WOPI-Override': 'PUT',
      'Content-Type': 'application/octet-stream',
      'X-COOL-WOPI-IsModifiedByUser': String(opts.isModifiedByUser ?? true),
      'X-COOL-WOPI-IsAutosave': String(opts.isAutosave ?? false),
      'X-COOL-WOPI-IsExitSave': String(opts.isExitSave ?? false),
    };
    if (opts.timestamp) headers['X-COOL-WOPI-Timestamp'] = opts.timestamp;
    const res = await this.request(this.fileUrl(src, '/contents', accessToken), accessToken, { method: 'POST', headers, body: new Uint8Array(bytes) });
    const body = await res.text().catch(() => '');
    if (res.status === 200) {
      let lastModifiedTime: string | undefined;
      try {
        lastModifiedTime = (JSON.parse(body) as { LastModifiedTime?: string }).LastModifiedTime;
      } catch {}
      return { status: 200, lastModifiedTime };
    }
    if (res.status === 409) {
      let conflict = false;
      try {
        conflict = (JSON.parse(body) as { COOLStatusCode?: number }).COOLStatusCode === 1010;
      } catch {}
      return { status: 409, conflict, body };
    }
    return { status: res.status, body };
  }

  /** Save as a new file beside this one; Nextcloud picks a free name near `suggestedName`. */
  async putRelativeFile(src: WopiSource, accessToken: string, bytes: Uint8Array, suggestedName: string): Promise<{ status: number; name?: string }> {
    const headers = {
      'X-WOPI-Override': 'PUT_RELATIVE',
      'X-WOPI-SuggestedTarget': encodeUtf7(suggestedName),
      'X-WOPI-Size': String(bytes.length),
      'Content-Type': 'application/octet-stream',
    };
    const res = await this.request(this.fileUrl(src, '', accessToken), accessToken, { method: 'POST', headers, body: new Uint8Array(bytes) });
    if (!res.ok) return { status: res.status };
    const json = (await res.json().catch(() => ({}))) as { Name?: string };
    return { status: res.status, name: json.Name };
  }
}
