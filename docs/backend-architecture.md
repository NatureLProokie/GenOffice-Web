# Backend architecture: contract, core, adapters

GenOffice keeps React + TypeScript front ends and the Electron desktop shell.
Backend capabilities live in a pure Node service so desktop, browser web mode, a
future Vue/other front end, and a Docker/headless deployment all call the same
implementation.

## Layers

```
packages/api-contract          transport-neutral types, channel ids, ApiError
packages/backend-core          pure Node business logic + BackendCore method table
  ├─ backend-adapter-electron  ipcMain adapter (desktop preloads unchanged)
  └─ backend-adapter-web       WebSocket/HTTP adapter + standalone Node server
apps/shell                     Electron shell + React renderer + web static host
apps/docs                      Docs editor module (uses shared library logic)
```

- **`@genoffice/api-contract`** owns `API_METHODS`, `HOME_CHANNELS`, request/result
  types, and `ApiError`. No Electron or Node runtime imports.
- **`@genoffice/backend-core`** owns the business logic. `createBackendCore(deps)`
  and the `register*Service` helpers register the implemented methods; the core
  is transport-agnostic and never imports `electron`. Electron-specific concerns
  (starred file index, CLI runner, file dialog/trash hooks, menu broadcasts) are
  injected as callbacks from the shell. Imports from `@genoffice/electron-utils`
  use explicit leaf modules only; core must not import its aggregate entry point
  or Electron-facing modules. Shared helpers such as file-path classification,
  OOXML encryption, atomic writes, image-data decoding, and headless-export
  metadata are usable from both Node hosts.
- **`@genoffice/backend-adapter-electron`** maps each registered core method to
  the same `ipcMain` channel name. Existing desktop preloads keep using
  `ipcRenderer.invoke` unchanged.
- **`@genoffice/backend-adapter-web`** exposes the same methods over the browser
  bridge (`invoke`), `POST /api/rpc`, and the existing `/api/convert` /
  `/api/info` upload routes. `startBackendHttpServer(core)` runs the service on
  plain Node with no Electron dependency.

The standalone entry (`apps/shell/src/standalone/entry.ts`) wires its own
`BackendCore`, the Web adapter, WebSocket and HTTP server, and the same React
editors built by Vite. No Electron process is required. The desktop shell wires
one core into both its IPC and embedded Web adapters. The IPC list comes from
`core.methods()`; Whiteboard attaches separately to check the sender frame.

The shared services supply editor language, display name and shell-owned
one-shot editor startup values such as new-document and headless-export targets,
the queued-workbook state, detached-window count, and Docs password-intent
revision operations. Electron routes prepared DOCX opens, password retries,
normal saves, and recovery writes through core. Electron still owns document
pickers and legacy-format preparation, then passes an authorized DOCX path to
the shared open service. The Docs-side completion hook restores Electron path
grants and tab state after core opens the bytes. Docs Save As and Save New now
also use core, with Electron providing the native dialog and export authorization.
Password intents and lazy-media sources live in backend-core and are shared with
the Docs module.

The Docs theme gallery and theme file operations, template gallery reads, keyboard
override persistence, and Docs/Slides file rename or move operations are also
registered in backend-core. Their interactive directory and save dialogs are
provided by the adapter context. Mail-merge source parsing and output naming
utilities, source loading and merged-document writing are handled by the shared
service. Docs linked-media reads, image picks, image-to-clipboard payload validation
and metadata preparation, AI media analysis and image
generation, remote image fetching, and explicitly authorized MCP output saves
also run through core. The shell supplies localized dialog text and validates
the per-renderer write grant. Link target resolution and existence checks also
run in core; Electron supplies the native open-or-reveal action.
Docs spell word validation, ignore-word lifetime, dictionary language filtering
and ignored-word persistence are coordinated in backend-core. Electron provides
its Chromium spell dictionary and replacement operation through adapter context;
a plain Web host without a spell engine reports no available dictionaries.
AI provider settings, model discovery, searches, one-shot chat and streamed tool
calls are also implemented once by `registerAiProviderService`. The shell and
standalone Docs, HTML, Sheets, Slides and Whiteboard Electron entries bind that service
through the Electron adapter; standalone editors omit methods already owned by
the shell. Whiteboard keeps only its panel-position preference locally and
retains its main-frame check at the adapter boundary. Stream
identities include the transport and renderer/session id, so matching numeric
ids across Web, HTTP and Electron cannot cancel another caller's stream.
Slides' temporary spelling-language selection and restoration also run through
the shared service, with hosts that follow text language left in control.
Docs cross-renderer link-source offers and bookmark claims also run in core.
Core validates the live source session and accepts bookmark acknowledgements
only from that source renderer. Both adapters broadcast bookmark requests;
the Docs main module no longer maintains a separate link-offer registry.
Docs keyboard dialogs build their menu command catalog directly from the shared
menu layout and localized host strings. This UI metadata no longer requires
`docs:key-catalog` IPC and updates when the renderer language changes.
Renderer-scoped core sessions use both adapter transport and sender id, since a
WebSocket tab id can numerically overlap an Electron WebContents id. HTTP RPC
uses the validated `X-GenOffice-Session-ID` header to retain and isolate editor
sessions across requests in both the shell-hosted and standalone Node servers.
The Electron adapter keeps one abort signal for each WebContents and aborts it
when that renderer is destroyed so shared session services can release state.
Sheets routes its standard workbook session through core on Electron and Web,
including XLSX/XLSM open, password retry, range/formula/filter/find reads, media
and package metadata reads, recalculation, external-link and connection
queries, chunked edits, save, recovery, CSV and legacy import, CSV export,
merge-source sessions, and close. Recovery files keep the desktop naming scheme,
Electron merge sources require an attachment grant, and CSV Save As uses a
one-time path grant. Slides model operations are registered by backend-core and
the Electron adapter routes those methods into the same live
session used by the Slides module. This includes file renames, action settings,
header/footer edits, equation insertion and extraction, slide/layout master
editing, Notes/Handout master editing, and inherited guide reads. The module
retains window lifecycle, native clipboard, printing, file pickers,
rendering-dependent image decoding, and other host-only interactions.
Slides render reads, view-setting reads and writes, and ordinary save/Save As
now use the same live core session; the host supplies destination selection and
path synchronization callbacks.
Slides `open-path` now uses that same service as well: core performs file
validation, PPTX parsing, session creation, recent-file registration and
renderer-scoped authorization, while Electron injects legacy-format conversion,
crash-recovery confirmation and path-grant checks.
AI-created CSV/XLSX workbooks and Docs/Slides AI-created documents are routed
through shared core methods; adapters provide localized confirmation and the
desktop tab-opening callback.
The shared `document-creation` service also validates AI-created DOCX/PDF/MD/HTML
requests, normalizes file names, chooses conflict-free targets, atomically writes
standalone files and records/opens results. Electron Docs injects its blank-tab
callback for DOCX and a hidden renderer for PDF; standalone Node supplies the
Playwright DOCX/PDF renderers and recent-file callback.
Zotero command execution and TCP framing are shared in `zotero-command-service`
and `zotero-wire`. Electron and WebSocket callers use the same renderer request
events and typed response RPC, with transport/caller identity checks, concurrent
command exclusion, reply timeouts and disconnect cleanup. The standalone Node
host connects to Zotero on that host's loopback interface; remote browsers do not
connect to a Zotero instance on their own machine. HTTP-only clients cannot run
interactive commands without an event transport. Docs' standalone Electron entry
only forwards to this service when Shell has not taken ownership of its channels.
DOCX lazy-media source tracking and zip materialization live in
`backend-core/src/docx-lazy-media.ts`. The Docs Electron protocol handler and
the standalone Node `/__media` route both serve bytes from that service, with
the standalone route protected by the web access token.

## Browser deployment and routing checks

The [PostgreSQL deployment](../packaging/docker/README.web.md#browser-login-with-postgresql)
uses the same distribution. The Web gateway handles login cookies, the account
UI and WebSocket upgrades. The contract exposes public member, session and
policy fields. The core owns password verification, session expiry, membership,
access policy and transactional request counts. A small supervisor assigns
each account its own Linux UID, home directory and Node worker, so open editor
sessions, settings, document roots, thumbnails and search indexes are scoped
to one user. The gateway revokes live sockets on logout, password changes
and account suspension. Idle workers stop after 15 minutes without a connection.

The shared model appears as a reserved endpoint in the ordinary model picker.
Only the gateway resolves the upstream key. Streaming chat, regular chat and
file naming use the same quota for that account. Personal providers retain
their normal behavior. The account smoke test starts a separate database and
checks UI actions, file isolation, conversion, model updates, quota enforcement,
account lifecycle and session persistence across a Web restart.

Run `npm run web:package` from the repository root and `npm start --prefix dist/web`
to serve Home and the seven editors from a relocatable Node distribution.
The package includes the Sheets binary for the build platform. Chromium supplies
print layout and image processing; set `CHROME_PATH` when needed. See the
[Docker build](../packaging/docker/README.web.md) for Linux deployment.

`npm run web:audit` compares the preload inventory, core registrations, contract
and a live standalone Node server. The inventory contains 718 invokes and 49
one-way messages. All 681 contract methods are present on the server, with no
missing or extra registrations. The 99 host interactions cover native resources,
window controls and renderer messages; there are no unclassified channels or
duplicate core/host owners. The two adapters handle these interactions as follows:

- Window, tab and Shell navigation calls (`home:new-*`, `home:open-path`,
  `home:browse`, `tabs:*`, `win:*`, settings navigation, and update flows)
  control the host UI lifecycle. File creation and validation used by these
  flows belongs in the shared services; opening, focusing, detaching and
  navigating windows belongs in the Electron adapter. Standalone Web exposes
  browser navigation where a matching view exists.
- Printer, certificate-store, screen-capture, microphone, native clipboard,
  character viewer and presenter-window calls require operating-system or
  native UI resources. Document preparation and signing with caller-supplied
  key material can be shared, while resource discovery and interaction remain
  host capabilities.
- Renderer acknowledgements and status events (dirty state, close/save results,
  command state, headless-export completion, MCP readiness/results, and
  context-menu coordination) are transport protocol messages between a
  renderer and its host. They are not backend methods. Web uses RPC results and
  browser events for equivalent flows where supported.
- Docs document-replacement confirmation and close-state coordination now run
  through core, with prompts and discard-path authorization supplied by the
  adapter. Result-tab opening, HTML presentation and Sheets EMF clipboard export
  remain host operations. If an operation changes document data, reads or writes
  files, or implements format behavior, it belongs in the shared core; only the
  prompt, tab or native-resource action belongs in an adapter.

`npm run web:verify` copies the package outside the checkout and runs it with a
fresh profile. The browser checks cover all eight pages, local upload, editing,
save and download, print handoff, presenter windows, clipboard and board transfers.
RPC checks exercise editor sessions, conversion, PDF export, recovery-related
file moves and MCP. The upload, Home AI and MCP conversion checks extract text
from the generated files. Neither Web command launches the desktop shell.

The standalone adapter runs layout jobs in isolated Chromium tabs. A single-use
ticket binds one WebSocket to the source editor, input path, output path and
format. The host accepts two jobs at a time, expires a job after 45 seconds and
cancels it when the upload disconnects. Temporary inputs stay out of Recent.
The same renderer handles PDF layout, DOCX to HTML and HTML to DOCX for
`POST /api/convert`, Home AI and MCP's `convert_document`. The latter two run
the bundled CLI with the usual input and overwrite checks. A private Node IPC
pipe carries the rendering request back to the Web host. Direct conversions
such as DOCX to Markdown and CSV to XLSX use the Node engines.

## Migrated capabilities

The following capabilities use the same models and session state across hosts.
PDF chunk reads share strict offset validation and filesystem behavior.
PDF merge inputs share the 1 GiB aggregate limit and sequential-read policy; the
active document path is session-authorized, selected attachments are a
one-operation dialog grant, and the host supplies the generated-tab callback.
Electron keeps
the system print dialog and printer dispatch, while the same core creates and
authorizes the imposed PDF for both hosts. The Electron PDF convert command keeps its dialog,
password prompt, progress and tab-opening flow in the shell while invoking the
same core byte converter. Digital signature inspection uses the same authorized
PDF parser in both adapters. Core handles file-backed certificates and signing;
access to an OS certificate store depends on the host. PDF untitled-document
auto-rename also shares its
no-clobber move, collision handling, and session grant update across hosts;
Electron only synchronizes tab and recent-file state after the move. Remaining
module IPC handles native and renderer-hosted capabilities.

Sheets PDF export now uses one shared core flow for session-scoped part
collection, page-variant rendering, ordered PDF assembly, path selection and
atomic file writing. Electron and standalone Node inject their own HTML-to-PDF
renderer and destination chooser. The separate `workbook:print` operation hands
the laid-out HTML to the local browser print dialog or the native printer.

For Slides object previews the standalone Web adapter starts an isolated
browser tab for the source editor. A short-lived, single-use job binds one
WebSocket to the input, editor and output PDF. Core renders the first PDF page
to a cropped PNG using PDFium and embeds it alongside the editable object.
Presenter and audience tabs can read the same unsaved deck. The browser
clipboard carries a preview and a type marker for editable in-app pastes.

Docs close confirmation now uses one shared core policy for clean, dirty,
autosaving and unresponsive renderer states. The renderer reports its save state
and save result through the contract, while each adapter provides the prompt;
Electron binds the same core policy to its native window and tab close guards.
Recovery cleanup is limited to the document registered in that renderer session.

Whiteboard load, update, save, autosave, recovery, Visio import/export, copied
objects, links, picture validation and insertion execute in the shared whiteboard
runtime. Electron's module IPC bridge checks the sender frame and forwards to
`BackendCore`; the runtime injects native clipboard, document insertion and PDF
rendering callbacks. In Web mode the browser handles copying PNGs and sends
validated board pictures to a Docs or Slides tab with an acknowledgement.
PDF merge also runs in core: both hosts provide a multi-file picker,
then core reads, validates, merges and writes the result.

| Methods / channels                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     | Core module                                                                                                      |
| ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ---------------------------------------------------------------------------------------------------------------- |
| `settings:read`, `settings:write`                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      | `backend-core/src/settings.ts`                                                                                   |
| `kb:list`, `kb:search`, `kb:read`, `kb:create-document`                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                | `backend-core/src/knowledge-base.ts`                                                                             |
| `conversion:run`, `conversion:info`                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    | `backend-core/src/conversion.ts`                                                                                 |
| `home:recents`, `home:starred*`, `home:stat-paths`, `home:toggle-star`, `home:unstar-paths`, `home:star-folder-files`, `home:remove-recent`                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            | `backend-core/src/home-service.ts` + `library.ts`                                                                |
| `home:rename-file`, `home:duplicate-file`, `home:delete-files`                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         | `backend-core/src/home-service.ts` + `tab-duplicate.ts`                                                          |
| `home:folder-*`, `home:list-folder`, `home:move-paths`, `home:folder-delete`                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           | `backend-core/src/home-service.ts` + `folder-tree.ts` + `folder-roots.ts`                                        |
| `home:get/set-*` preferences (`language`, `theme`, `document-theme`, `measurement-unit`, `author-name`, `legacy-import-prompt`, `pdf-default-zoom`, `auto-save-default`, `csv-import-limit`, `tab-sleep`, `stay-on-home`, `restore-last-session`, `excluded-folders`, `analytics`, `ai-panel-prefs`, `default-save-dir`, `onboarding-seen`)                                                                                                                                                                                                                                                                                                                                                                            | `backend-core/src/preferences.ts`                                                                                |
| `home:search-files`, `home:rerank-search`, `home:get/set-file-search-settings`, `home:test-file-search-rerank`                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         | `backend-core/src/search-service.ts` + `file-index/*`                                                            |
| `home:star-prompt-*`, `home:cloud-projects*`                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           | `backend-core/src/home-service.ts` + `cloud-projects.ts` + `star-prompt.ts`                                      |
| `home:account-status`, `home:account-logout`                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           | `backend-core/src/account-service.ts`                                                                            |
| `home:github-stars`                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    | `backend-core/src/github-stars.ts`                                                                               |
| `home:get-mcp-status`, `home:set-mcp-settings`, `home:get/clear-mcp-logs`, `home:open-mcp-log-file`                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    | `backend-core/src/mcp-service.ts`                                                                                |
| `home:get-default-app-status`, `home:set-default-app`                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  | `backend-core/src/default-app.ts`                                                                                |
| `ai:suggest-file-name`                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 | `backend-core/src/ai-naming-service.ts`                                                                          |
| `project:resolveChat`, `project:appendChat`, `project:loadChat`, `project:rebindChat`, `project:listChats`, `project:deleteChat`                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       | `backend-core/src/project-service.ts` + `project-store`                                                          |
| `kb:cli-context`, `kb:run-cli`                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         | `backend-core/src/home-cli.ts` + `mcp/cli-runner.ts` + `mcp/headless-cli.ts`                                     |
| recent/starred persistence (docs menu too)                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             | `backend-core/src/library.ts` + `starred-files.ts`                                                               |
| Docs open, password-protected open, save, Save As, Save New, file metadata and recovery writes, bounded image download and Save Image As                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               | `backend-core/src/editor-runtime-service.ts`                                                                     |
| Zotero local search, collections, collection item pages and citation data                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                              | `backend-core/src/zotero-local-api.ts` + `editor-runtime-service.ts`                                             |
| PDF-to-DOCX/PPTX/XLSX/Markdown/HTML conversion, authorized file/chunk reads, XFA marker scan, untitled status, print-sheet imposition and release, blank PDF creation, PDFium initialization, password retry targets, and output authorization                                                                                                                                                                                                                                                                                                                                                                                                                                                                         | `backend-core/src/pdf/office-conversion.ts` + `pdf/file-read.ts` + `pdf/blank-pdf.ts` + `pdf/runtime-service.ts` |
| Sheets workbook open, encrypted password retry/update, range/formula/filter/find and metadata reads, recalculation, external links/connections, CSV and legacy import/export, merge sessions, recovery, chunked edits, save and close, AI CSV/XLSX creation and CSV format confirmation                                                                                                                                                                                                                                                                                                                                                                                                                                | `backend-core/src/sheets-runtime-service.ts` + `xlsx-sidecar-client.ts` + `workbook-save-transfers.ts`           |
| Slides open/new blank, rendering, slide and shape insertion/deletion/reordering, image/media/model insertion and replacement, remote image thumbnails, image-sequence, PDF and streamed-video output, file and directory selection, internal cross-tab element/slide copy, paste and reuse, Selection Pane, alt text, safe hyperlinks/actions, find/replace, text/font/paragraph/effects/fill/stroke edits, canvas and custom-geometry transforms, table edits/styles, edit scripts and transactions, undo/redo, slide/layout and Notes/Handout master editing, inherited guides, layouts, themes, transitions, narration metadata, notes/handout print data, comments, sections, properties, read-only state and save | `backend-core/src/slides-runtime-service.ts` + `slides-pdf-export.ts`                                            |
| PDF standard paper defaults, locale selection, queue validation, and adapter-delegated platform paper lookup (`pdf:paper-sizes`)                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       | `backend-core/src/pdf/runtime-service.ts`                                                                        |
| Slides outline import, attachment picker and validation, bounded text extraction and image reads with per-renderer path grants                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         | `backend-core/src/slides-outline*.ts` + `backend-core/src/slides-attachments-service.ts`                         |
| Slides AI document creation (validated request/session and shared document creator callback)                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           | `backend-core/src/slides-runtime-service.ts`                                                                     |

Pure Node modules moved out of `apps/shell/src/main` (compatibility shims keep
the old import paths): `app-settings`, `recent-files`, `knowledge-base`,
`cloud-projects`, `folder-roots`, `folder-tree`, `rename-validation`,
`per-folder-watch`, `file-targets`, `app-routing`, `star-prompt`, `last-session`,
`open-documents`, `home-cli`, `default-app`, `dropped-files`, `tab-duplicate`,
`atomic-write`, `csv-import-limit`, `analytics`, `ai-naming`,
`ai-naming-provider`, `imported-skills`, `skill-target`, `control-server`,
`gsk-app-id`, `update-resume`, `object-preview`, `headless-export`, `task-limit`,
`launch-paths`, `mcp/cli-runner`, `mcp/headless-cli`, `mcp/mcp-server`,
`mcp/mcp-logger`, `file-index/*`.

## Electron shell boundary (stays in `apps/shell/src/main`)

- Window/tab lifecycle, native menus, menus/tabs IPC, detached windows, bounds.
- Native dialogs, file pickers, `shell.openExternal` / `showItemInFolder`,
  clipboard, `shell.trashItem` and path-grant ledger (passed into core hooks).
- Custom protocols, renderer serving, web-share server lifecycle, single-instance
  lock, deep links, auto-updater, printing, headless hidden-window exporters.
- Editor-app main modules (`apps/*/src/main`) that drive live Electron renderers
  and their preload IPC; project/chat persistence is registered by core. The
  Slides PDF exporter is shared, while Electron and standalone Node inject their
  own hidden browser window for rendering.
  Browser tabs handle local clipboard, permission prompts for screen capture
  and recording, and print dialogs on the user's device. The standalone service
  does not start desktop windows or open a system browser on the server.

## Adding a capability

1. Add types and a method id/contract entry in `packages/api-contract`.
2. Implement it in `packages/backend-core` and register it from
   `createBackendCore` or a `register*Service` helper (inject shell dependencies
   through `deps`).
3. Register the service in both host entry points and add a typed renderer
   wrapper if needed. Run `npm run web:audit` to detect missing bindings.
4. Remove the old handler from the owning app module when the core path is live.

The knowledge-base mention grant (kb:grant-mention) validates against the starred corpus in core. Electron delegates the renderer-scoped grant to the
shell path ledger; standalone Node treats starred paths as its readable corpus.
