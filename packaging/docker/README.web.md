# Docker Web server

The Web image serves Home and seven editors using Node and the Web adapter.
It includes Chromium for layout jobs and the Linux Sheets engine. Electron
and a desktop session are not required.
Build it from the current checkout, including local contract, service, and UI
changes, with the reviewed stage script:

    node tools/stage-web-context.mjs
    docker build -f packaging/docker/Dockerfile.web -t genoffice-web:local dist/genoffice-web-stage
    node tools/stage-web-context.mjs --clean

The stage starts from the tracked HEAD archive and overlays only recognized
build inputs from the working tree. It lists those inputs in
dist/genoffice-web-stage/LOCAL-CHANGES.txt. Use the --clean option after the
build to remove the marked staging directory.

## Browser login with PostgreSQL

Run the commands from the repository root. Use the image built above:

    docker tag genoffice-web:local genoffice-web:accounts
    docker compose -f packaging/docker/compose.accounts.yaml up -d --wait

Open [GenOffice](http://127.0.0.1:8931/). On an empty database, enter an email
and type the same password (10–256 characters) twice to create the first
administrator. There is no default password. Registration, adding a member and
changing a password also require confirmation. Login only asks for the password
once. Choose the account menu
in Home, then **Workspace management** (or open [/account](http://127.0.0.1:8931/account))
to add members, enable self-registration, disable an account or set a daily
shared-model request limit. Registration is off by default. Changing a password
signs out that account on all devices. An active session lasts seven days.
See the [Chinese user guide](../../docs/i18n/README.web.zh-CN.md) for the exact interface labels.

Under **Shared AI model**, set an OpenAI-compatible base URL (including its API
prefix, e.g. `https://example.org/v1`), model ID and optional key. The service
must be reachable from the Web container. For a model running on the Docker
Desktop host, use `host.docker.internal` instead of localhost. The gateway stores
the key in PostgreSQL; it never supplies it to editors. Re-enter the key when
changing the base URL. Clear both URL and model to turn off sharing. The default
for accounts without a configured personal provider is the workspace model.
Naming, connection tests and chat each count toward the shared limit at dispatch,
including upstream errors. A blank limit is unlimited; zero disables usage.
Local login does not grant access to a Genspark subscription.

Compose publishes only the Web port on loopback. Set `GENOFFICE_PORT` to change
it. Stop this deployment with `docker compose -f packaging/docker/compose.accounts.yaml down`.
Keep the named volumes together: `pgdata` contains accounts, sessions and model
policy, `workspaces` holds individual documents and settings, and `database-key`
and `web-key` hold generated database credentials. The first user is created
only once. The single-user volumes below are independent; upload old documents
into the intended account using the browser.

Test with an isolated Compose project on port 18961 (override with
`GENOFFICE_TEST_PORT`) and a temporary model fixture:

    node tools/smoke-workspace-accounts.mjs genoffice-web:accounts

## Single-user access token

Start the image with persistent settings and documents on an unused port:

    docker run --rm -p 8931:8931 -v genoffice-web-data:/home/node/.config/GenOffice -v genoffice-web-files:/home/node/Documents/GenOffice genoffice-web:local

Open the URL printed by the server from the Docker host. The container binds
to 0.0.0.0:8931 while advertising and validating localhost by default. To open
GenOffice from another machine or publish on a different port, configure the
address clients use. For example, the following serves
http://office.example.com:8080 while listening on port 8931 in the container:

    docker run --rm -p 8080:8931 -e GENOFFICE_WEB_HOST=office.example.com -e GENOFFICE_WEB_PUBLIC_PORT=8080 -v genoffice-web-data:/home/node/.config/GenOffice -v genoffice-web-files:/home/node/Documents/GenOffice genoffice-web:local

The server generates a browser access token on startup, and exposes MCP only
when enabled in the saved application settings. Chromium and Noto fonts support
browser printing, Slides PDF export, and documents using CJK text.

Run the image smoke test:

    node tools/smoke-docker-web.mjs genoffice-web:local

The test starts an isolated container, opens the browser pages, exercises local
upload and download, checks the text of documents converted over HTTP and by
the Home AI tool, and saves a file through the shared WebSocket API. The test
driver uses a local Playwright Chromium build or the executable in CHROME_PATH.
