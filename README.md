# wordcraft-wopi

Open Nextcloud documents in [WordCraft](https://github.com/storytold/wordcraft) instead of Collabora Online,
with real-time co-editing, by putting a small server where Collabora would be.

Nextcloud's office integration (`richdocuments`) already handles file actions, access tokens, permissions,
public-share guests, versions, templates and the *New document* menu. It talks to its office server over WOPI.
This server answers those WOPI calls the way Collabora does, so `richdocuments` keeps working unchanged. The
editor itself is Rust compiled to WebAssembly and runs in the browser. The server only serves files, relays edits
and saves.

> **Status: pilot.** Docs only (.docx and .odt). Spreadsheets and presentations get a clear "not supported yet"
> message. The editor is the co-editing build of WordCraft from
> [craft-collab-suite](https://github.com/hossamTahaHussein/craft-collab-suite), a one-person fork of WordCraft
> 0.12.0. Upstream WordCraft is designing its own co-editing (RFC-0020), and this server is built so the editor can be
> swapped once that lands.

## How it fits together

```
Nextcloud page ─form POST─▶ :9990 /browser/wc/edit        host page (this repo, host/)
                               └ same-origin iframe ─▶ WordCraft (editor/, sha256-pinned)
host page ⇄ Nextcloud   richdocuments' postMessage protocol (Frame_Ready, Document_Loaded, UI_Close…)
host page ⇄ server      /api/session/:sid/{contents,token,save,events}; wss /relay
server ─WOPI, proof-signed─▶ Nextcloud /apps/richdocuments/wopi/files/{id}
Nextcloud ─▶ :9980      /hosting/discovery, /hosting/capabilities, /cool/convert-to (internal only)
```

- **Two listeners.** `:9980` is for Nextcloud (`richdocuments`' `wopi_url`) and never goes through the public
  Ingress. `:9990` is for browsers (`public_wopi_url`).
- **Co-editing** goes through the [craft-collab-embed](https://github.com/ledoent/craft-collab-embed) relay,
  running inside this server. Every person's edits pass through it; the longest-connected editor's browser
  autosaves, and this server writes that save to Nextcloud with `PutFile`.
- **Only what reached Nextcloud counts as saved.** The editor reports a save to the relay before the upload has
  finished. The host page holds that report back until this server confirms the `PutFile`
  ([host/save-gate.ts](host/save-gate.ts)).
- **Conflicts work like Collabora's.** Every save carries the file's last-known modified time. If the file was
  changed elsewhere (desktop sync, WebDAV), Nextcloud refuses the save and everyone in the document chooses between
  *Keep my version* and *Load the other version*.
- **Rooms follow the file.** A file changed elsewhere while nobody is editing it opens fresh from Nextcloud. Edits
  not yet saved are never thrown away to make that happen.

The rules behind each of these are in [src/office.ts](src/office.ts), with a test for each in
[tests/unit/office.test.ts](tests/unit/office.test.ts).

## Running it

```sh
pnpm install
pnpm fetch-editor          # download and verify the pinned editor (editor.lock.json)
pnpm build
PUBLIC_URL=https://office.example.com \
ALLOWED_WOPI_HOSTS=https://cloud.example.com \
RELAY_SECRET=$(openssl rand -hex 24) \
SESSION_KEY=$(openssl rand -hex 32) \
PROOF_KEY_FILE=./proof-key.pem \
DATA_DIR=./data \
node dist/server.js
```

Or use the container: `docker build -t wordcraft-wopi .`

| Variable | Meaning |
| --- | --- |
| `PUBLIC_URL` | Where browsers reach `:9990`, i.e. richdocuments' `public_wopi_url` |
| `ALLOWED_WOPI_HOSTS` | Origins of the Nextcloud servers that may use this server. A `WOPISrc` pointing anywhere else is refused before any request is made |
| `FRAME_ANCESTORS` | Origins that may frame the editor (defaults to `ALLOWED_WOPI_HOSTS`) |
| `RELAY_SECRET` | Signs relay join tokens (16+ characters) |
| `SESSION_KEY` | 64 hex characters; encrypts the WOPI access tokens kept in `DATA_DIR` |
| `PROOF_KEY_FILE` | RSA private key (PEM) used to sign every WOPI request; mount it from a Secret. `PROOF_KEY_OLD_FILE` holds the previous key during a rotation |
| `DATA_DIR` | Rooms, sessions and saves waiting to be retried. **Holds whole documents**: put it on an encrypted volume |
| `SAVE_IDLE_MS` / `SAVE_MAX_MS` | Autosave timing: after 1 s of quiet, at most 3 s after the first edit |
| `WORDCRAFT_CLI` | Upstream WordCraft's command line, for thumbnails and PDF (`/cool/convert-to`). The image has it at the default, `/opt/wordcraft/wordcraft-cli` |

Run **one replica** (`strategy: Recreate`). The relay keeps each document's live state in memory, so a rolling
update would briefly run two relays on the same file. On SIGTERM the server flushes and stops.

## Replacing Collabora in an existing Nextcloud

For the retired pilot (`ledoent/infra` `deployments/nextcloud-demo`), the swap is:

1. In the `collabora` Deployment, replace the image with `ghcr.io/ledoent/wordcraft-wopi`, pinned by digest (the
   `image` workflow publishes `main` and `sha-<commit>` from every push to `main`, for amd64 and arm64;
   `docker buildx imagetools inspect ghcr.io/ledoent/wordcraft-wopi:main` prints the digest). Set the
   variables above, and mount the proof key and a `DATA_DIR` volume. Keep the Service name `collabora`, and
   expose both `9980` and `9990`.
2. Point the `office.ledoweb.com` Ingress at port **9990**. Port 9980 stays internal.
3. Run `occ config:app:set richdocuments timeout --value=60`. The default 15 s is short for a first load, which
   downloads about 17 MB of editor.
4. Run `configure-office.sh` unchanged: `wopi_url=http://collabora:9980`, the same `public_wopi_url`, the same
   allowlist, then `richdocuments:activate-config`.

## What it doesn't do (yet)

- **No spreadsheets or presentations.** richdocuments offers them anyway, because its file-type list is
  hardcoded, so they open to a clear "not supported yet" message instead of an error.
- **No secure view.** Watermarked or hide-download shares are refused: the editor has its own export and download
  paths and couldn't honour those settings.
- **Thumbnails come from a different WordCraft.** `/cool/convert-to` (PNG thumbnails, PDF) uses upstream
  WordCraft's command line (`cli.lock.json`), because the co-editing fork doesn't publish one. Its layout can differ
  slightly from the editor's. Conversion is advertised only if a self-test passes at start; without the CLI,
  Nextcloud shows file icons instead.
- **No locks.** Nothing is locked, because the pilot has no `files_lock` app.
- **Closing a tab without ✕ can leave the last few edits unsaved for a while.** Edits made in the last second or
  two before the tab closed stay in the relay (on disk) until the next person opens the document. The internal
  `/metrics` reports how many rooms are in that state.
- **The editor's own Version history panel is empty.** The relay is told to keep no versions, because Nextcloud
  has its own. Use Nextcloud's versions sidebar; restoring a version there while the document is open reloads
  everyone.

## Tests

```sh
pnpm typecheck && pnpm lint && pnpm test                    # unit
pnpm exec playwright test -c playwright.fake.config.ts      # browser: real editor, fake Nextcloud (no Docker)
bash compose/e2e.sh collabora                               # real Nextcloud 33 + richdocuments 10.3.2, baseline
bash compose/e2e.sh wordcraft                               # the same suite against this server
```

The compose stack uses `nextcloud.localhost:8080` and `office.localhost:8080`. Chromium resolves these on its
own. For Node on macOS, add `127.0.0.1 nextcloud.localhost office.localhost` to `/etc/hosts`.

### Benchmarks

The `results` workflow takes the same measurements against both backends and publishes one report, in its job
summary and its `results` artifact. To take them against a local compose stack:

```sh
python3 -m venv .venv && .venv/bin/pip install python-docx==1.2.0 odfpy==1.4.1
.venv/bin/python tests/bench/make_corpus.py test-results/corpus   # generated, never committed
bash compose/up.sh wordcraft                                       # or collabora
BACKEND=wordcraft CORPUS=test-results/corpus pnpm bench            # test-results/bench-*.json, fidelity-*/
node scripts/report.mjs test-results > results.md
```

- **Footprint** ([tests/bench/footprint.spec.ts](tests/bench/footprint.spec.ts)):
  - the office container's memory and CPU (`docker stats`), while idle, with one editor, with five editors in one
    document, and with five documents;
  - how long each cold open takes;
  - what each tab receives from the office server over HTTP and WebSocket, by the time the document opens and over
    the whole scenario;
  - the memory the browser adds (Linux only).
- **Fidelity** ([tests/bench/fidelity.spec.ts](tests/bench/fidelity.spec.ts)): each corpus document is opened, one
  word is appended, and the saved file is compared with the original. The comparison covers text, paragraphs,
  headings, list items, tables, pictures, comments, tracked changes and bold runs
  ([tests/bench/structure.ts](tests/bench/structure.ts)).
- **Page renders** ([scripts/render-compare.mjs](scripts/render-compare.mjs)): page 1 of every original and saved
  file is drawn by one stand-alone Collabora, so the pixel diff measures the saved file, not each backend's renderer.
  It needs that Collabora on `:9980`; [the workflow](.github/workflows/results.yml) has the `docker run` line.

GitHub's runners have no GPU, so every WordCraft tab draws in software on the same four cores. Open times with
several tabs measure the runner more than they would a laptop with working graphics.

## Licence

Apache-2.0. See [NOTICE](NOTICE) for the editor and relay this builds on. Based on WordCraft by the ArtCraft team,
which is not affiliated with this project.
