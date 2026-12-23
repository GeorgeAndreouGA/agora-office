# Greek Office · ΕΛΛΗΝΙΚΟ ΓΡΑΦΕΙΟ

Word (`.docx`), Excel (`.xlsx`) and PowerPoint (`.pptx`) editors that run entirely in the browser, with an
Ancient Greek look.

| | |
|---|---|
| **Papyros** (Πάπυρος) | Word editor: styles, lists, tables, pictures, shapes, charts, equations, headers and footers, page setup, table of contents, footnotes, comments, track changes, compare and combine, find and replace, word count, spell check, print, **PDF to Word** (a PDF becomes an editable Word document) |
| **Abakion** (Ἀβάκιον) | Excel editor: formulas and functions, multiple sheets, formatting, charts, sparklines, pivot tables, slicers, sort and filter, conditional formatting, data validation, named ranges, freeze panes, comments, protection, print |
| **Pinax** (Πίναξ) | PowerPoint editor: layouts and themes, text, shapes, pictures, tables, charts, transitions, animations, speaker notes, slideshow, print |
| **Hub** | Pick an editor, open a file, or drop one anywhere on the page; a dropped PDF (or **PDF to Word** on the Papyros card) opens in Papyros as a new Word document |
| **Phones and tablets** | Phones get a one-row header (back, file name, Save, ⋯ More) over the editors' own touch interface; tablets get the full editor, used by touch. All three apps |

The editors are [Euro-Office](https://github.com/Euro-Office) (based on ONLYOFFICE), run **entirely in the
browser with no document server**.

**Documents never leave the browser.** The container is a static file server; files are opened, edited and
saved inside the tab. They live in RAM only: reload or close the tab and they are gone unless saved (you are
warned first). In Chrome/Edge, **autosave writes back to the original file every 5 minutes** when there are
unsaved changes.

---

## Deploy on the Raspberry Pi

Requirements: Docker Engine with Compose v2 on a **64-bit** system (arm64 Raspberry Pi OS or amd64), and the
host nginx that already holds your TLS certificate. A 32-bit Pi cannot build the image itself (see Building).

```bash
# 1. Say who may use it: set GREEK_ALLOWED_IPS in .env (see "IP allow-list" under Security)
cd greek-office
cp .env.example .env

# 2. Build and start (bound to 127.0.0.1:8088 only)
docker compose up -d --build

# 3. Check it
docker compose ps                      # STATUS should become "healthy"
curl -s http://127.0.0.1:8088/healthz  # -> ok
```

```bash
# 4. Host nginx: paste deploy/host-nginx-subpath.conf into your HTTPS server block,
#    change /something/ to the path you want, then:
sudo nginx -t && sudo systemctl reload nginx
```

Open `https://your-domain/something/`. The same build works at any subpath or at the domain root without
rebuilding: all asset URLs are relative, and the host nginx strips the prefix. Requests to `/something` without
the trailing slash are redirected.

Change the local port with `GREEK_PORT=9000 docker compose up -d` (and in the host nginx `proxy_pass`).

> **Upgrading from "Agora Office":** the compose project, image and container are now `greek-office`, and the
> port variable is `GREEK_PORT` (was `AGORA_PORT`). On the Pi, stop the old one first with
> `docker compose down` run from the *old* checkout (or `docker rm -f agora-office`), then
> `docker compose up -d --build`. The default port 8088 and the host nginx snippet are unchanged unless you
> set a custom port.

### Building

The build downloads the official Euro-Office Document Server image (about 1 GB, pinned by digest), takes the
editor files from it and throws the rest away. The finished image is about 200 MB.

- **On the Pi:** the first `docker compose up -d --build` needs about 9 GB of free disk for the download and
  the build stages, and up to ~3 GB of RAM. `docker builder prune` and `docker image prune -a` give the space
  back afterwards.
- **On a faster PC, for the Pi:**
  ```bash
  docker buildx build --platform linux/arm64 -t greek-office:2.0.0 --load .
  docker save greek-office:2.0.0 | gzip | ssh pi 'gunzip | docker load'
  # then on the Pi: docker compose up -d   (no --build)
  ```
  The download and build stages run natively on the PC (their output is plain static files), so there is no
  slow emulation. `--platform linux/arm/v7` builds for a 32-bit Pi the same way.

### Resource limits (docker-compose.yml)

| Limit | Value | Why |
|---|---|---|
| CPU | 1.0 of 4 cores | static files need very little |
| Memory | 128 MB hard, 32 MB reserved | nginx uses roughly 10–20 MB |
| Swap | none (`memswap_limit` = memory) | protects the SD card |
| Processes | 64 | stops fork bombs |
| Open files | 4096 | |
| Logs | json-file, 5 MB × 2 | caps SD-card writes |
| /tmp | 16 MB tmpfs, `noexec,nosuid,nodev` | the only writable path |

> **Raspberry Pi OS:** if `docker info` prints `WARNING: No memory limit support`, the memory cgroup is off.
> Add `cgroup_enable=memory cgroup_memory=1` to the end of the single line in `/boot/firmware/cmdline.txt`
> (older images: `/boot/cmdline.txt`) and reboot. Without it Docker silently ignores the memory limits.

These limits cover the server only. Editing happens in the visitor's browser, so heavy workbooks use the
memory of the PC doing the editing, not the Pi.

---

## Security

**Container**
- Runs as unprivileged user 101 and `cap_drop: ALL` with `no-new-privileges`
- Read-only root filesystem; only a small `noexec` tmpfs at `/tmp`
- Published on `127.0.0.1` only, so it is unreachable from the network except through the host nginx
- The stock start-up scripts that rewrite config are removed, as is `apk` from the runtime image. The only
  start-up step left is `docker/entrypoint.sh`, which writes the allow-list table to `/tmp`
- Multi-stage build: no Node, sources or build tools in the final image; `npm ci --ignore-scripts`
  (no dependency install hooks run); no source maps shipped
- Healthcheck, resource limits and rotated logs

**nginx (container)**
- Serves `GET`/`HEAD` only (anything else returns 405); 1 KB body limit; short timeouts; `server_tokens off`
- Allow-list routing: only `/`, `/index.html`, `/assets/*`, the editor folder `/office-<hash>/*`,
  `/favicon.svg`, `/LICENSE`, `/NOTICE` and `/healthz`; everything else, including dotfiles, returns 404
- `absolute_redirect off`, so internal host and port never leak behind the proxy
- **IP allow-list** (`GREEK_ALLOWED_IPS` in `.env`): comma-separated IPv4/IPv6 addresses or CIDR ranges that may
  enter; everyone else gets `403`. `all` lets everyone in. It is checked on the real client address (`X-Real-IP`) and
  leaves `/healthz` open. Apply a change with `docker compose up -d`, which recreates the container (no rebuild, a
  brief interruption); `docker compose restart` keeps the old value. Compose refuses to start if the variable is
  missing or empty, and a bad entry stops the container (`docker logs greek-office` says why), so a mistake never
  opens the app. While it restricts, a request that carries no `X-Real-IP` (e.g. `curl` straight at the port) is
  refused too; use `curl -H 'X-Real-IP: <allowed ip>'` to test. Mirror the same addresses on the host nginx so both
  layers agree.
- Per-client rate limits (60 req/s, burst 300, 100 connections). The container restores the real visitor address
  from `X-Real-IP`, trusted only from private Docker bridge ranges. The host nginx must therefore keep
  `proxy_set_header X-Real-IP $remote_addr;` (the sample does); without it all visitors share one bucket
- Headers on every response:
  - a strict **Content-Security-Policy**: `script-src 'self' 'wasm-unsafe-eval'` (WebAssembly only; no `eval`,
    no inline scripts), `connect-src 'self'`, `object-src 'none'`, `base-uri 'none'`, `form-action 'none'`,
    `frame-ancestors 'none'` (`'self'` for the editor files, which the app shows in a frame of its own)
  - COOP + COEP (the page is cross-origin isolated) and CORP
  - `nosniff`, `X-Frame-Options: DENY` (`SAMEORIGIN` for the editor files), `Referrer-Policy: no-referrer`,
    a restrictive `Permissions-Policy`
- `index.html` is `no-store`; hashed assets and the editor folder (named after its contents) are `immutable`
  for a year and gzipped at build time, so the Pi spends no CPU compressing

**The editors** are upstream code, changed at build time by `frontend/office/prepare.mjs`: inline scripts are
moved into files and the one template that used `eval` runs through an interpreter, so the policy above needs
no exceptions; features that would contact a server (service worker, "insert from URL", plugins, macros, chat,
co-editing) are removed or switched off.

**Host nginx (sample)**: HSTS, `GET`-only, 1 KB body limit, optional per-client rate limit.

**The gate** (`frontend/src/lib/fileGate.ts`): every file is inspected before an editor sees it.
- Only `.docx`/`.xlsx`/`.pptx`, checked by extension **and** content; a Word file renamed `.xlsx` is refused
- Refused: macro-enabled files (`.docm`/`.xlsm`/`.pptm`/`.ppsm`, `vbaProject.bin`), ActiveX, templates
  (`.dotx`/`.xltx`/`.potx`), add-ins (`.ppam`), slide-show files (`.ppsx`), legacy `.doc`/`.xls`/`.ppt`,
  password-protected files, and anything that is not a valid OOXML package
- Zip-bomb limits: 50 MB file, 1 GB expanded, 20,000 parts, compression ratio over 1000:1 refused
- Path-traversal names refused; any DTD/entity declaration (XXE, billion laughs) before the root element of a
  package XML part is refused however far into the prolog it sits, as are UTF-16/32-encoded parts
- External relationships that make Word or Excel fetch remote content when the saved file is later opened are
  refused: remote templates (`attachedTemplate`), linked OLE objects, sub-documents, frames. Plain external
  hyperlinks and images are allowed; workbook-to-workbook links are allowed but open without a write handle
- Workbooks with timelines or embedded objects, which the editor cannot keep, are opened **without** a write
  handle: Save and autosave go to a new file (suggested `… (edited).xlsx`), so the original is never damaged

**Memory only**: documents are never written to browser storage. The editors keep view preferences (zoom,
theme, comment order, recent languages) in localStorage; no document content, IndexedDB, cache, service worker
or cookie is used (the tests check this).

---

## How saving works

| Browser | Open | Save | Autosave (5 min) |
|---|---|---|---|
| Chrome / Edge | file picker or drag & drop, keeps a handle | writes back to the same file | silent write to the same file |
| Firefox / Safari | file picker or drag & drop | downloads a copy | not possible; the header says so |

- Silent writes need HTTPS, which your host nginx provides.
- Autosave runs only when there are unsaved changes; the header counts down to it only then.
- Renaming a document that was opened from a file makes the next Save a Save As, so the original file is never
  silently overwritten under its old name.
- Edits made while a save is in progress keep the document marked unsaved.
- Chrome asks once per file for write permission. The header then shows **Turn on autosave for this file**;
  your first **Save** also grants it.
- New documents show **Choose where to autosave** until saved once.
- `Ctrl+S` saves and `Ctrl+Shift+S` saves as, in the header or inside the editor. The other shortcuts are the
  editors' own.
- Autosave waits while a spreadsheet cell is being typed in, and tries again a few seconds later.

## Exporting and printing

**File ▸ Download as** inside each editor makes a copy in another format, converted in the tab by the editors'
own converter (WebAssembly):

| Editor | Formats |
|---|---|
| Papyros | DOCX, PDF, PDF/A, ODT, RTF, TXT |
| Abakion | XLSX, PDF, PDF/A, ODS, CSV |
| Pinax | PPTX, PDF, PDF/A, ODP |

**Print** opens the browser's print dialog on a PDF made the same way. On phones and tablets, or in a browser
without a PDF viewer, it downloads the PDF instead.

## PDF to Word

**PDF to Word** on the Papyros card, or a `.pdf` dropped anywhere on the hub, turns a PDF into a new Word
document and opens it in Papyros. It runs in the tab with PDF.js: nothing is uploaded, and the converter
(about 1.7 MB, 0.5 MB compressed) is only downloaded the first time someone converts a PDF.

The result is ordinary, flowing Word content, not a copy of the page made of text boxes, so you can type,
insert lines, Find & Replace and count words as in any document:

- lines are joined back into paragraphs, also across page breaks; larger text becomes Heading 1 to 3;
- typed numbers and bullets become real Word lists that renumber themselves;
- bold, italic, superscript and the font (Office names for LibreOffice's look-alike fonts) are kept;
- pictures are placed where they stood; two-column pages are read one column after the other;
- running headers, footers and page numbers are left out, and so is text set at an angle (watermarks).

The exact page layout is not kept. Tables become lines with tabs between the cells; colours, links,
form fields and annotations are not carried over. Scanned pages have no text to read (there is no OCR):
a PDF made only of scans is refused, and scanned pages inside another PDF come across as pictures.
Password-protected and damaged PDFs are refused with a message. Up to 1,000 pages and the usual 50 MB file
limit. Save writes a new `.docx` (Save As the first time); the PDF itself is never changed. A message says
what was converted and what was left out.

---

## What is supported, honestly

The editors are the Euro-Office editors (version 9.3.10), so their feature set is what you get, minus what needs
a server:

- **Not available:** editing together with others, chat, version history, password encryption, mail merge,
  plugins and macros, "insert from URL", and opening or saving formats other than `.docx`, `.xlsx` and `.pptx`
  (the Download as copies above are export only). Macro-enabled files are refused at the gate.
- **Kept from your file:** the editors rewrite the file when they save it. Content they understand is kept;
  embedded fonts are carried over by the app; a few rarely used parts (printer settings, newer Word style
  metadata, parts invented by other software) can be dropped. Keep the original of a file that matters.
- **Fonts:** the editors ship their own, including Carlito, Caladea and Liberation (the same metrics as
  Calibri, Cambria, Arial, Times New Roman and Courier New), so pages break as in Office.
- **Spell check:** English, Greek, German, French, Spanish, Italian, Dutch and Portuguese, in the browser.
- **First open** of an editor downloads about 20 MB; after that the browser caches it.
- There is no copy of Microsoft Office in the test setup: saved files are checked with LibreOffice.

---

## Project layout

```
Dockerfile                    takes the editors from the Euro-Office image, builds the app, serves with nginx
docker-compose.yml            Pi limits, 127.0.0.1 binding, hardening
.env.example                  template for .env (GREEK_ALLOWED_IPS)
docker/entrypoint.sh          validates GREEK_ALLOWED_IPS and writes the nginx allow-list table
docker/nginx.conf             container nginx (read-only FS, /tmp only)
docker/security-headers.conf  CSP and the other headers of the app
docker/editor-headers.conf    the same for the editor files
deploy/host-nginx-subpath.conf  snippet for your host nginx
frontend/                     React + Vite app
  office/                     prepare.mjs (adapts the upstream editor files), glue.js (stands in for the
                              document server), greek.css (colours), fetch.sh (editor files for dev)
  src/hub/                    the Greek Office hub
  src/office/                 the editor screen and the bridge to the editor frame
  src/pdfImport/              PDF -> Word: extract (PDF.js, in a worker), layout (lines to paragraphs,
                              headings, lists), docx (writes the .docx)
  src/lib/                    gate, file access, autosave session, config
tests/                        Playwright end-to-end check and test files
```

## Development

```bash
cd frontend
npm ci
npm run office     # once: puts the editor files in public/office/ (needs Docker)
npm run dev        # http://127.0.0.1:5173
npm run build      # type-check + production build of the app into dist/
```

## Tests

Unit tests (Node 22 or newer, no browser):

```bash
cd frontend && npm test
```

End to end, in real Chromium via Playwright (Python), against the built image so that nginx and its security
policy are part of the test:

```bash
docker compose up -d --build
python3 tests/office_e2e.py http://127.0.0.1:8088/
python3 tests/pdf_import_e2e.py http://127.0.0.1:8088/   # PDF to Word
```

It checks the hub, the gate refusing 15 kinds of hostile file, existing Word, Excel and PowerPoint files
opening and saving back with their content, saving and autosave to the same file, typing and saving on a
desktop and on a phone, inserting charts, PDF export, and that nothing is requested from another site, blocked
by the policy or left in browser storage. Saved files are also opened with LibreOffice when it is installed.
Start the container with `GREEK_ALLOWED_IPS=all` (or one that lets the test in) while testing.

The test files in `tests/fixtures/` are made by `tests/make_fixtures.py`, `tests/make_feature_fixtures.py` and
`tests/make_pdf_fixtures.py`.

## Maintenance

- `docker compose build --pull && docker compose up -d` picks up patched base images.
- The editors are pinned by digest (`EDITORS_IMAGE` in the `Dockerfile`). To upgrade, change the digest and
  build: `prepare.mjs` stops with a message if one of its changes no longer applies. Then run the tests.
- `npm audit` reports no known vulnerabilities in the app's own packages. The editors' bundled libraries are
  updated by upgrading the editors.

## Licence

Greek Office is free software under the **GNU Affero General Public License, version 3** ([LICENSE](LICENSE)).
If you let other people use it over a network, you must offer them the source code of the version they use,
including your changes; the link in the hub footer (`frontend/src/hub/Hub.tsx`) is that offer, so point it at
your own repository if you change the code.

The editors are Euro-Office (AGPL-3.0), based on ONLYOFFICE by Ascensio System SIA. Greek Office is not
affiliated with or endorsed by either. See [NOTICE](NOTICE) for everything it is built on. Versions up to 1.2.0
were released under Apache-2.0.
