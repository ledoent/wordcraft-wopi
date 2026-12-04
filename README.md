# wordcraft-wopi

Open Nextcloud documents, spreadsheets and presentations in [WordCraft](https://github.com/storytold/wordcraft),
[GridCraft](https://github.com/storytold/gridcraft) and [DeckCraft](https://github.com/storytold/deckcraft) instead
of Collabora Online, with real-time co-editing, by putting a small server where Collabora would be.

Nextcloud's office integration (`richdocuments`) already handles file actions, access tokens, permissions,
public-share guests, versions, templates and the *New document* menu. It talks to its office server over WOPI.
This server answers those WOPI calls the way Collabora does, so `richdocuments` keeps working unchanged. The
editors themselves are Rust compiled to WebAssembly and run in the browser. The server only serves files, relays
edits and saves.

> **Status: pilot.** The editors are the co-editing builds from
> [craft-collab-suite](https://github.com/hossamTahaHussein/craft-collab-suite), a one-person fork of the ArtCraft
> team's editors:
>
> | Files | Editor | Based on |
> | --- | --- | --- |
> | .docx, .odt | Craft Docs | WordCraft 0.12.0 |
> | .xlsx | Craft Sheets (alpha) | GridCraft |
> | .pptx | Craft Slides (alpha) | DeckCraft |
>
> Everything else richdocuments offers (.ods, .odp, .csv, .ppt, drawings…) gets a clear "not supported yet"
> message. Upstream WordCraft is designing its own co-editing (RFC-0020), and this server is built so the editors can
> be swapped once that lands.
>
> Tested against Nextcloud 35.0.3 with richdocuments 12.0.2 (the compose stack). richdocuments releases are tied to
> one Nextcloud major each; the mimetype list this server answers is checked against the pinned release
> (`node scripts/richdocuments-mimetypes.mjs <tag>` regenerates it).

## How it fits together

```
Nextcloud page ─form POST─▶ :9990 /browser/wc/edit        host page (this repo, host/)
                               └ same-origin iframe ─▶ Craft Docs, Sheets or Slides (editor/<app>/, sha256-pinned)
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
  ([host/save-gate.ts](host/save-gate.ts)). A save the person makes (Ctrl+S, the File menu) is stored only once
  the relay has their last keystrokes, so the file is never ahead of the room.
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
pnpm fetch-editor          # download and verify the pinned editors (editor.lock.json)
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
| `EDITOR_DIR` | The editors, one folder per app (`docs/`, `sheets/`) as `pnpm fetch-editor` writes them. The image has them at the default, `/app/editor`. A format whose editor is missing opens to the "not supported yet" message |
| `SAVE_IDLE_MS` / `SAVE_MAX_MS` | Autosave timing: after 1 s of quiet, at most 3 s after the first edit |
| `WORDCRAFT_CLI` | Upstream WordCraft's command line, for document thumbnails and PDF (`/cool/convert-to`). The image has it at the default, `/opt/wordcraft/wordcraft-cli` |
| `DECKCRAFT_CLI` | Upstream DeckCraft's command line, for presentation thumbnails and PDF. The image has it at the default, `/opt/deckcraft/deckcraft-cli` |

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
   downloads about 17 MB of editor (each editor once, then cached).
4. Keep richdocuments' `doc_format` at its default, `ooxml`: *New spreadsheet* then makes an .xlsx. Set to ODF, it
   would make .ods files, which open to the "not supported yet" message.
5. Run `configure-office.sh` unchanged: `wopi_url=http://collabora:9980`, the same `public_wopi_url`, the same
   allowlist, then `richdocuments:activate-config`.

## What it doesn't do (yet)

- **Spreadsheets only as .xlsx, presentations only as .pptx.** richdocuments offers every type anyway, because its
  file-type list is hardcoded, so the rest open to a clear "not supported yet" message instead of an error. Craft
  Sheets opens .ods (values only, formulas lost), .csv and .xlsm, but saves them all as .xlsx, so it isn't given them.
  Craft Slides can't open .odp, .ppt or .pptm at all.
- **Craft Sheets and Craft Slides are alpha** (each about half of its roadmap, by its own count), and every
  autosave rewrites the file with what the editor kept. In our round trips Sheets keeps formulas, number formats,
  merged cells, conditional formatting, validation, names, frozen panes, comments and charts, though its README says
  charts are simplified when saved. Slides keeps text, tables, pictures, shapes, charts and speaker notes; its
  README says animations are flattened, and it was never tested against a corpus of real decks.
- **Craft Slides autosaves twice over.** It hands back its own `.deckcraft` format, so for each autosave the host
  page asks it for the `.pptx` as well and stores that ([host/storable.ts](host/storable.ts)). A big deck is
  exported twice per autosave; raise `SAVE_IDLE_MS` if that shows. (Ctrl+S is the page's own, and exports once.)
  The editor hands every `.deckcraft` over the same way, unmarked, so its own *Export as .deckcraft* saves the
  presentation instead of downloading a `.deckcraft`.
- **A viewer can type into a Craft Sheets cell.** Craft Sheets 2.0.0 accepts the read-only switch without enforcing
  it. Nothing a viewer types is saved or reaches anyone else (this server refuses their saves and the relay their
  edits), and the status bar says so.
- **Damaged files aren't opened for editing.** The editors open a damaged file as an empty document without saying
  so, and autosave would then write that over the file. Before a file starts a co-editing session, it must be the
  format its name says, and every XML part in it must match its checksum and end properly; otherwise richdocuments
  shows why.
- **Templates must already be in the file's format.** Nextcloud writes a template's bytes into the new file, and
  Collabora converts them on first open; the editors can't. So a file made from a template of its own kind (a
  `.dotx` for a `.docx`, an `.ott` for an `.odt`) opens, and one made from another kind (an `.ott` for a `.docx`) is
  refused with a message saying so. A blank *New* file keeps the blank richdocuments writes into it.
- **No secure view.** Watermarked or hide-download shares are refused: the editor has its own export and download
  paths and couldn't honour those settings.
- **Thumbnails come from the upstream editors.** `/cool/convert-to` (PNG thumbnails, PDF) uses upstream WordCraft's
  command line for documents and upstream DeckCraft's for presentations (`cli.lock.json`), because the co-editing
  fork publishes neither. Their layout can differ slightly from the editors'. Each is used only if its self-test
  passes at start. Spreadsheets always show Nextcloud's icon: GridCraft's command line draws no images. So do .ppt
  and .rtf files, which richdocuments 12 also sends for thumbnails and neither tool reads. DeckCraft's tool is large
  (91 MB), and the image carries it.
- **No locks.** Nothing is locked, because the pilot has no `files_lock` app.
- **Closing a tab without ✕ can leave the last few edits unsaved for a while.** Edits made in the last second or
  two before the tab closed stay in the relay (on disk) until the next person opens the document. The internal
  `/metrics` reports how many rooms are in that state.
- **The editors' own Share and Version history don't know about Nextcloud.** Craft Docs' Share button opens its
  export page (the copies download to the computer; nothing is shared), and its Version history panel is empty,
  because the relay is told to keep no versions when Nextcloud has its own. The page's bar has Nextcloud's: **Share**
  and **Versions** open Nextcloud's sidebar on that tab, as Collabora's buttons do, for signed-in people (not link
  guests or old versions). Restoring a version there while the document is open reloads everyone. In Nextcloud
  35.0.3 the sidebar opens partly under the document: the Viewer measures the sidebar while it is still sliding in
  (`getViewerWidthBesideSidebar`), and Collabora gets the same.
- **Links the editors open are filtered.** Web and mail links in a document open in a new tab with no way back into
  the editor; `javascript:`, `data:` and other schemes open nothing, and nor do the editors' Help › Community and
  About links to the suite's GitHub.

## Tests

```sh
pnpm typecheck && pnpm lint && pnpm test                    # unit
pnpm exec playwright test -c playwright.fake.config.ts      # browser: real editor, fake Nextcloud (no Docker)
bash compose/e2e.sh collabora                               # real Nextcloud 35 + richdocuments 12.0.2, baseline
bash compose/e2e.sh wordcraft                               # the same suite against this server
```

The compose stack uses `nextcloud.localhost:8080` and `office.localhost:8080`. Chromium resolves these on its
own. For Node on macOS, add `127.0.0.1 nextcloud.localhost office.localhost` to `/etc/hosts`.

### Benchmarks

The `results` workflow takes the same measurements against both backends and publishes one report, in its job
summary and its `results` artifact. To take them against a local compose stack:

```sh
python3 -m venv .venv && .venv/bin/pip install python-docx==1.2.0 odfpy==1.4.1 openpyxl==3.1.5 python-pptx==1.0.2
.venv/bin/python tests/bench/make_corpus.py test-results/corpus   # generated, never committed
bash compose/up.sh wordcraft                                       # or collabora
BACKEND=wordcraft CORPUS=test-results/corpus pnpm bench            # test-results/bench-*.json, fidelity-*/
node scripts/report.mjs test-results > results.md
```

- **Footprint** ([tests/bench/footprint.spec.ts](tests/bench/footprint.spec.ts)):
  - the office container's memory and CPU (`docker stats`), while idle, with one editor, with one workbook or one
    deck open, with five editors in one document, and with five documents;
  - how long each cold open takes;
  - what each tab receives from the office server over HTTP and WebSocket, by the time the document opens and over
    the whole scenario;
  - the memory the browser adds (Linux only).
- **Fidelity** ([tests/bench/fidelity.spec.ts](tests/bench/fidelity.spec.ts)): each corpus file is opened, one
  word is added (at the end of a document, in an empty cell of a workbook, on the first slide of a deck), and the
  saved file is compared with the original ([tests/bench/structure.ts](tests/bench/structure.ts)). Documents: text,
  paragraphs, headings, list items, tables, pictures, comments, tracked changes and bold runs. Workbooks: cell text,
  sheets, formulas, merged ranges, conditional formats, validations, names, charts, comments and frozen panes.
  Decks: text, slides, tables, pictures, charts and slides with speaker notes.
- **Page renders** ([scripts/render-compare.mjs](scripts/render-compare.mjs)): page 1 of every original and saved
  file is drawn by one stand-alone Collabora, so the pixel diff measures the saved file, not each backend's renderer.
  It needs that Collabora on `:9980`; [the workflow](.github/workflows/results.yml) has the `docker run` line.

GitHub's runners have no GPU, so every WordCraft tab draws in software on the same four cores. Open times with
several tabs measure the runner more than they would a laptop with working graphics.

## Licence

Apache-2.0. See [NOTICE](NOTICE) for the editors and relay this builds on. Based on WordCraft, GridCraft and
DeckCraft by the ArtCraft team, which is not affiliated with this project.
