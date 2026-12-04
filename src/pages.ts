// The pages richdocuments frames: the editor host page, and the pages that tell richdocuments a
// document can't be opened here (so it shows its own error box instead of timing out). All of
// them load host/host.js and read their settings from an inert JSON script element, so the
// Content-Security-Policy needs no inline script.

import { RICHDOCUMENTS_MIMETYPES, isEditable, type App } from './mimetypes.js';
import type { Session } from './state.js';

export interface HostConfig {
  kind: 'edit' | 'unsupported' | 'error';
  /** For unsupported/error pages: what richdocuments shows. */
  message?: string;
  /** Where to post richdocuments messages (CheckFileInfo PostMessageOrigin, or the WOPI host). */
  postMessageOrigin?: string;
  sid?: string;
  mode?: Session['mode'];
  role?: Session['role'];
  baseFileName?: string;
  ext?: string;
  app?: App;
  name?: string;
  lang?: string;
  closeButton?: boolean;
  /** Offer Nextcloud's sharing sidebar. */
  share?: boolean;
  /** Offer Nextcloud's versions sidebar. */
  versions?: boolean;
  /** When the WOPI access token expires (epoch ms). */
  tokenTtl?: number;
  relayUrl?: string;
  editorSrc?: string;
  webgl?: boolean;
}

const escapeHtml = (s: string) => s.replace(/[&<>"']/g, (c) => `&#${c.charCodeAt(0)};`);
/** JSON safe inside <script type="application/json">: no `</script>` or comment openers. */
const scriptJson = (value: unknown) => JSON.stringify(value).replace(/</g, '\\u003c').replace(/>/g, '\\u003e').replace(/&/g, '\\u0026');

export function hostPage(config: HostConfig): string {
  const title = config.baseFileName ? escapeHtml(config.baseFileName) : 'WordCraft';
  return `<!DOCTYPE html>
<html lang="${escapeHtml(config.lang || 'en')}">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="referrer" content="no-referrer">
<title>${title}</title>
<link rel="stylesheet" href="/browser/wc/host/host.css">
<script type="application/json" id="wc-config">${scriptJson(config)}</script>
<script type="module" src="/browser/wc/host/host.js"></script>
</head>
<body class="wc-${config.kind}">
<header id="wc-bar" hidden>
  <span id="wc-title">${title}</span>
  <span id="wc-status" role="status" aria-live="polite"></span>
  <span id="wc-people"></span>
  <button type="button" id="wc-share" class="wc-action" hidden title="Share this file in Nextcloud">Share</button>
  <button type="button" id="wc-versions" class="wc-action" hidden title="This file's versions in Nextcloud">Versions</button>
  <button type="button" id="wc-close" hidden aria-label="Close document">&#x2715;</button>
</header>
<div id="wc-banner" role="alert" hidden><span id="wc-banner-text"></span><span id="wc-banner-actions"></span></div>
<main id="wc-editor"><p id="wc-loading">Opening ${title}&hellip;</p></main>
</body>
</html>`;
}

/** richdocuments discovery: every mimetype it may ask about, the ones an installed editor edits to
 * the editor page. */
export function discoveryXml(publicUrl: string, proofKey: Record<string, string>, apps: ReadonlySet<App>): string {
  const zone = publicUrl.startsWith('https:') ? 'external-https' : 'external-http';
  const attr = (s: string) => escapeHtml(s);
  const entries = RICHDOCUMENTS_MIMETYPES.map((mime) => {
    const urlsrc = isEditable(mime, apps) ? `${publicUrl}/browser/wc/edit?` : `${publicUrl}/browser/wc/unsupported?`;
    return `    <app name="${attr(mime)}"><action name="edit" ext="" urlsrc="${attr(urlsrc)}"/></app>`;
  });
  const key = Object.entries(proofKey)
    .map(([k, v]) => `${k}="${attr(v)}"`)
    .join(' ');
  return `<?xml version="1.0" encoding="utf-8"?>
<wopi-discovery>
  <net-zone name="${zone}">
${entries.join('\n')}
    <app name="Capabilities"><action name="getinfo" ext="" urlsrc="${attr(`${publicUrl}/hosting/capabilities`)}"/></app>
  </net-zone>
  <proof-key ${key}/>
</wopi-discovery>
`;
}

/**
 * What richdocuments learns about this "office server". `productVersion` is deliberately
 * 24.04.0.0: at 21.11 or later richdocuments brands the app "Nextcloud Office", and at 24.04.5.2
 * or later (or with no version) it calls Collabora's form-filling endpoints, which this server
 * doesn't have (richdocuments lib/Service/CapabilitiesService.php). Everything else is off
 * until the shim can do it.
 */
export function capabilities(version: string, serverId: string, convertTo: boolean): Record<string, unknown> {
  return {
    'convert-to': { available: convertTo },
    hasMobileSupport: false,
    hasProxyPrefix: false,
    hasTemplateSaveAs: false,
    hasTemplateSource: false,
    hasWASMSupport: false,
    hasZoteroSupport: false,
    hasDocumentSigningSupport: false,
    hasSettingIframeSupport: false,
    productName: 'WordCraft',
    productVersion: '24.04.0.0',
    productVersionHash: version,
    serverId,
  };
}
