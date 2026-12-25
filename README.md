# GenOffice Web

**[简体中文使用指南](docs/i18n/README.web.zh-CN.md)** · [Open GenOffice on this computer](http://127.0.0.1:8931/) · [Docker setup](#start-with-docker) · [Single-user mode](#run-without-postgresql) <!-- lang-switcher -->

**GenOffice Web developer and maintainer:** [@NatureLProokie](https://github.com/NatureLProokie) · Based on [GenOffice](https://github.com/genspark-ai/genoffice)

GenOffice Web is a self-hosted office suite. Open a Word document, edit a workbook, present slides, or work with PDFs, Markdown, HTML and whiteboards from a browser. The Web server runs on Node.js without Electron. You can edit files without configuring an AI model.

**Already running?** Open [http://127.0.0.1:8931/](http://127.0.0.1:8931/) on the Docker host and [sign in](#sign-in-and-manage-accounts). If someone else hosts your workspace, use the address they gave you. The default Docker setup only accepts connections from the host computer.

## Start with Docker

Use this setup for email and password login, private workspaces and an optional shared AI model. Docker Compose starts the Web server and PostgreSQL 17 together.

You need a **Git checkout** of this repository, Git, `tar`, Node.js 22.12 or later, and Docker with Compose v2 and Linux containers. Run these commands from the repository root. The image builds the Sheets engine and includes Chromium and fonts, so you do not need a local Rust toolchain or a separate database.

```sh
node tools/stage-web-context.mjs
docker build -f packaging/docker/Dockerfile.web -t genoffice-web:accounts dist/genoffice-web-stage
node tools/stage-web-context.mjs --clean
docker compose -f packaging/docker/compose.accounts.yaml up -d --wait
```

The first three commands build the image and remove the temporary build directory. Once the image exists, only the last command is needed to start the service. To update after a source change, run all four again.

Open [GenOffice Web](http://127.0.0.1:8931/). The first visit to an empty database shows **Create administrator**. If you see **Sign in**, an administrator already exists. The account screens are in Chinese; [see the exact labels and steps](docs/i18n/README.web.zh-CN.md).

## Sign in and manage accounts

- **First administrator:** Enter an email address and the same 10–256 character password twice. There is no default password.
- **Add a member:** Open the account menu in Home, choose **Workspace management**, or go directly to [/account](http://127.0.0.1:8931/account). Under member management, enter the member's email and confirm their initial password. Self-registration is off by default. Enable it here if you want a registration link on the login page.
- **Returning users:** Sign in with your email and password. Each account has its own files, recent list and settings. To change your password, open [/account](http://127.0.0.1:8931/account), enter the current password and confirm the new one. Changing it signs the account out on all devices.

## Edit a file and download the result

1. On Home, click **Open Local File** → **Upload from this device** and choose a file, or drag it onto Home. To start from scratch, click **+** and pick an editor.
2. Edit in the browser tab. Use **Save** or `Ctrl+S`. If prompted, choose a name and a folder in your workspace.
3. Return to **Recent** on Home. Open the file's **…** menu and choose **Download to this device**. You can also click **Download** beside the file in the file picker.

**Save updates the server copy.** The file you uploaded stays unchanged on your computer. For example, to continue working on `report.docx` tomorrow, open it from Recent instead of uploading it again. A second upload creates a separate copy.

| Editor     | Typical files          | What to try                                                   |
| ---------- | ---------------------- | ------------------------------------------------------------- |
| Docs       | `.docx`                | Edit text and tables, then export a PDF.                      |
| Sheets     | `.xlsx`, `.csv`        | Update formulas, build charts and print a worksheet.          |
| Slides     | `.pptx`                | Add images, run a presentation or export slides to PDF.       |
| PDF        | `.pdf`                 | Edit text, organize pages or convert to Word.                 |
| Markdown   | `.md`                  | Write notes with images and links.                            |
| HTML       | `.html`                | Edit and preview a page, then export to DOCX.                 |
| Whiteboard | `.whiteboard`, `.vsdx` | Draw a diagram and insert it into Docs or Slides as an image. |

If an editor or presentation does not open, allow pop-ups for this site. Print opens the browser's print dialog. Clipboard and screen capture features may require browser permissions and a local or HTTPS origin.

## Connect an AI model

An administrator can open [/account](http://127.0.0.1:8931/account) → **Shared AI model**, enter an OpenAI-compatible base URL including the API prefix, a model ID and an optional API key, then save. For example, if your service runs on the Docker Desktop host at port 11434, use `http://host.docker.internal:11434/v1` and a model ID that service provides. Inside the Web container, `localhost` refers to the container itself.

Members can use the shared model without receiving the administrator's key. In **Settings → AI Model**, use **Test connection** or add a personal endpoint. Try asking the AI panel to summarize an open document. A local GenOffice login does not include a Genspark subscription.

Under member management, a blank daily limit allows unlimited shared requests and `0` disables them. Chat, automatic naming and connection tests count when sent, even if the provider returns an error.

## Operate the Docker service

| Task                | Command                                                                                |
| ------------------- | -------------------------------------------------------------------------------------- |
| Check status        | `docker compose -f packaging/docker/compose.accounts.yaml ps`                          |
| Inspect recent logs | `docker compose -f packaging/docker/compose.accounts.yaml logs --tail 50 web postgres` |
| Stop and keep data  | `docker compose -f packaging/docker/compose.accounts.yaml down`                        |
| Start again         | `docker compose -f packaging/docker/compose.accounts.yaml up -d --wait`                |

Both `web` and `postgres` should be healthy. The `init` container exits after preparing credentials.

If port `8931` is busy, add `GENOFFICE_PORT=8932` to `.env` in the repository root. Use this command to start or update the service, then open [http://127.0.0.1:8932/](http://127.0.0.1:8932/):

```sh
docker compose --env-file .env -f packaging/docker/compose.accounts.yaml up -d --wait
```

Back up all four named volumes together: `pgdata` stores accounts and model policy, `workspaces` holds files and personal settings, and `database-key` and `web-key` hold database credentials. **Do not use `down -v` if you want to keep your data.** See the [Compose file](packaging/docker/compose.accounts.yaml) and [deployment guide](packaging/docker/README.web.md) for details.

## Run without PostgreSQL

For one user, the standalone Node server uses an access token and its own files and settings. It does not use the Compose accounts or volumes. [Single-user Docker instructions](packaging/docker/README.web.md#single-user-access-token) are also available.

To run from source, install Node.js 22.12+, npm 10+, Rust/Cargo and Chrome or Chromium. Stop any service already using port 8931, then run:

```sh
npm ci --ignore-scripts
cargo build --release --manifest-path apps/sheets/native/xlsx-engine/Cargo.toml --config apps/sheets/native/xlsx-engine/.cargo/config.toml
npm run web
```

Open the **full URL printed by the server**, including `?token=…`. Set `CHROME_PATH` if Chromium is outside a standard location. If you already have the Sheets binary, set `XLSX_SIDECAR_PATH` to its path and skip the Cargo command.

For scripts, replace `YOUR_TOKEN` with the printed token. This example uploads `report.docx` and saves the response as `report.pdf`:

```sh
curl --fail --header "Authorization: Bearer YOUR_TOKEN" --data-binary @report.docx "http://127.0.0.1:8931/api/convert?to=pdf&name=report.docx" --output report.pdf
```

## Development and verification

The React and TypeScript editors share an [API contract](packages/api-contract/) and [Node backend](packages/backend-core/). The [Web adapter](packages/backend-adapter-web/) serves browser requests. The [Electron adapter](packages/backend-adapter-electron/) connects the desktop shell to the same services. See the [architecture](docs/backend-architecture.md) for the host boundaries.

- `npm run web:package` builds `dist/web`. Copy it to a machine with the same OS and CPU architecture and run `npm start` from the copied directory.
- `npm run web:audit` checks browser routes against the contract. After packaging, `npm run web:verify` exercises the editors, file transfers and conversions.
- `node tools/smoke-workspace-accounts.mjs genoffice-web:accounts` tests the Docker image with a separate PostgreSQL database and browser profiles. Run it with project dependencies installed and Chrome or Chromium available.

[Contributing](CONTRIBUTING.md) · [Security](SECURITY.md) · [Privacy](PRIVACY.md) · [Third-party notices](NOTICE)

## License

GenOffice is licensed under the [Apache License 2.0](LICENSE), except for [`ee/`](ee/LICENSE), which is covered by the GenOffice Enterprise License. GenOffice and Genspark are trademarks of Mainfunc, Inc. The Apache license does not grant trademark rights; forks should use their own branding.
