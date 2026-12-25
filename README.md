<p align="center">
  <img src="docs/assets/readme/hero.webp" alt="GenOffice — the open-source AI Office suite: Docs, Sheets, Slides, PDF, Markdown and HTML" width="100%">
</p>

<h1 align="center">GenOffice Web</h1>

<p align="center"><b>A self-hosted, browser-based office suite powered by the GenOffice editors and a shared Node.js backend.</b><br>
Edit Word, Excel, PowerPoint, PDF, Markdown, HTML and whiteboard files from a browser tab — no Electron needed on the server.</p>

<p align="center"><b>Apache-2.0</b> · Node.js 22.12+ · Docker Compose · PostgreSQL 17</p>

<p align="center"><b>English</b> · <a href="docs/i18n/README.web.zh-CN.md">简体中文使用指南</a></p> <!-- lang-switcher -->

<p align="center">
  <a href="#features"><b>Features</b></a> ·
  <a href="#quick-start"><b>Quick start</b></a> ·
  <a href="#architecture"><b>Architecture</b></a> ·
  <a href="#documentation"><b>Documentation</b></a> ·
  <a href="#contributing"><b>Contributing</b></a>
</p>

GenOffice Web is the self-hosted web edition of [GenOffice](https://github.com/genspark-ai/genoffice), maintained by [@NatureLProokie](https://github.com/NatureLProokie). The React + TypeScript editors run in the browser, and one shared Node.js backend serves both the Web app and the Electron desktop shell. You can edit, save and convert files without configuring an AI model.

## Features

| Editor     | Typical files          | What you can do                                               |
| ---------- | ---------------------- | ------------------------------------------------------------- |
| Docs       | `.docx`                | Edit text and tables, then export a PDF.                      |
| Sheets     | `.xlsx`, `.csv`        | Update formulas, build charts and print a worksheet.          |
| Slides     | `.pptx`                | Add images, run a presentation or export slides to PDF.       |
| PDF        | `.pdf`                 | Edit text, organize pages or convert to Word.                 |
| Markdown   | `.md`                  | Write notes with images and links.                            |
| HTML       | `.html`                | Edit and preview a page, then export to DOCX.                 |
| Whiteboard | `.whiteboard`, `.vsdx` | Draw a diagram and insert it into Docs or Slides as an image. |

- **Browser-first, self-hosted.** The editors are React + TypeScript and the server is plain Node.js. No Electron, desktop session or local install is required on the host.
- **One backend, two adapters.** The editors talk to a single [API contract](packages/api-contract/). Document, conversion and editor session logic lives once in [backend-core](packages/backend-core/); the [Web](packages/backend-adapter-web/) and [Electron](packages/backend-adapter-electron/) adapters only translate transport and host events.
- **Real Office formats.** Open and save native `.docx`, `.xlsx` and `.pptx` files, edit PDF, Markdown, HTML and whiteboard files, and export to PDF or Word. Files stay on your server.
- **Private workspaces.** PostgreSQL-backed accounts keep each member's files, recent list and settings separate. An empty database shows a first-run setup page; there is no default password.
- **AI is optional.** Connect any OpenAI-compatible endpoint for the shared model, with per-member daily limits, or add a personal endpoint. Editing, saving and exporting work without AI.
- **Docker-ready.** Docker Compose starts the Web server and PostgreSQL 17 together, with Chromium, fonts and the Sheets engine already in the image.

## Quick start

### Docker with accounts

You need a Git checkout of this repository (with its `.git` directory), Git, `tar`, Node.js 22.12 or later, and Docker with Compose v2 using Linux containers. Run these commands from the repository root:

```sh
node tools/stage-web-context.mjs
docker build -f packaging/docker/Dockerfile.web -t genoffice-web:accounts dist/genoffice-web-stage
node tools/stage-web-context.mjs --clean
docker compose -f packaging/docker/compose.accounts.yaml up -d --wait
```

The first three commands prepare the build context, build the image and clean up the temporary directory. Once the image exists, only the last command is needed to start the service. To update after a source change, run all four again.

Open [http://127.0.0.1:8931/](http://127.0.0.1:8931/). On an empty database the page shows **Create administrator**; if you see **Sign in**, an administrator already exists. The default setup accepts connections from the Docker host only. Account labels and step-by-step instructions are in [the user guide](docs/web-guide.md#sign-in-and-manage-accounts).

### Single-user mode without PostgreSQL

For one user on a standalone Node server with an access token, see [Run without PostgreSQL](docs/web-guide.md#run-without-postgresql). From source you need Node.js 22.12+, npm 10+, Rust/Cargo and Chrome or Chromium:

```sh
npm ci --ignore-scripts
cargo build --release --manifest-path apps/sheets/native/xlsx-engine/Cargo.toml --config apps/sheets/native/xlsx-engine/.cargo/config.toml
npm run web
```

Open the **full URL printed by the server**, including `?token=…`. If you already have the Sheets binary, set `XLSX_SIDECAR_PATH` to its path and skip the Cargo command. Set `CHROME_PATH` if Chromium is outside a standard location.

## Architecture

The React + TypeScript editors share one backend through four workspace packages:

| Package                                                                   | Responsibility                                                 |
| ------------------------------------------------------------------------- | -------------------------------------------------------------- |
| [`packages/api-contract`](packages/api-contract/)                         | Shared API surface and types used by every host.               |
| [`packages/backend-core`](packages/backend-core/)                         | Document, conversion and editor session logic in pure Node.js. |
| [`packages/backend-adapter-web`](packages/backend-adapter-web/)           | HTTP and WebSocket transport for the browser app.              |
| [`packages/backend-adapter-electron`](packages/backend-adapter-electron/) | Connects the Electron desktop shell to the same core.          |

The desktop apps keep their Electron shell, while shared business logic lives in `backend-core`. A different front end or deployment only needs a new adapter, not a second implementation. See [backend architecture](docs/backend-architecture.md) for host boundaries and [the Docker guide](packaging/docker/README.web.md) for deployment details.

## Documentation

- [User guide](docs/web-guide.md) — deployment, accounts, editing, AI model, troubleshooting and development checks.
- [Chinese user guide](docs/i18n/README.web.zh-CN.md) — the same guide in Chinese.
- [Docker deployment guide](packaging/docker/README.web.md) — image build, accounts setup and single-user mode.
- [Backend architecture](docs/backend-architecture.md) — contract, core and adapter boundaries.
- [Security](SECURITY.md) · [Privacy](PRIVACY.md) · [Third-party notices](NOTICE)

## Development

The Web app shares the monorepo with the desktop apps. After `npm ci --ignore-scripts`:

- `npm run web` builds and starts the standalone Node server.
- `npm run web:audit` checks browser routes against the API contract.
- `npm run web:package` builds a portable `dist/web` bundle; `npm run web:verify` exercises the editors, file transfers and conversions after packaging.

See [Development and verification](docs/web-guide.md#development-and-verification) for details.

## Contributing

Contributions are welcome. Open an issue to report a bug or propose a feature, or submit a pull request. Local setup and the checks a change must pass are described in [CONTRIBUTING.md](CONTRIBUTING.md).

## Credits and license

GenOffice Web is developed and maintained by [@NatureLProokie](https://github.com/NatureLProokie), based on [GenOffice](https://github.com/genspark-ai/genoffice).

GenOffice is licensed under the [Apache License 2.0](LICENSE), except for [`ee/`](ee/LICENSE), which is covered by the GenOffice Enterprise License. GenOffice and Genspark are trademarks of Mainfunc, Inc. The Apache license does not grant trademark rights; forks should use their own branding.
