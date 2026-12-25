# GenOffice Web 中文使用指南

[打开本机服务](http://127.0.0.1:8931/) · [首次部署](#首次部署) · [编辑和下载文件](#编辑和下载文件) · [配置 AI 模型](#配置-ai-模型) · [English](../../README.md)

**GenOffice Web 开发与维护者：** [@NatureLProokie](https://github.com/NatureLProokie) · 基于 [GenOffice](https://github.com/genspark-ai/genoffice) 开发

GenOffice Web 可以在浏览器里编辑文档、表格、演示文稿、PDF、Markdown、HTML 和白板。服务端使用 Node.js，无需启动 Electron 桌面应用。普通编辑和保存不需要配置 AI。

- **服务已经启动**：在运行 Docker 的电脑上打开 [http://127.0.0.1:8931/](http://127.0.0.1:8931/)，按页面提示[创建管理员或登录](#账号和成员管理)。
- **管理员已经提供网址**：使用管理员给你的地址。`127.0.0.1` 指当前电脑，默认的 Docker 账号版只允许从部署它的电脑访问。
- **想在本机搭建服务**：按下面的步骤启动 Web 和 PostgreSQL。只供自己使用、无需账号管理时，也可以用[单用户版](#单用户版)。

## 首次部署

准备 Git、`tar`、Node.js 22.12 或更高版本，以及支持 Compose v2 的 Docker。Windows 上请启动 Docker Desktop，使用 Linux 容器。构建脚本会读取 Git 记录，请使用带 `.git` 的项目工作副本。

在仓库根目录（能看到 `package.json` 和 `packaging` 的目录）依次运行：

```sh
node tools/stage-web-context.mjs
docker build -f packaging/docker/Dockerfile.web -t genoffice-web:accounts dist/genoffice-web-stage
node tools/stage-web-context.mjs --clean
docker compose -f packaging/docker/compose.accounts.yaml up -d --wait
```

前三行准备构建文件、生成镜像并清理临时目录。最后一行启动 Web 和 PostgreSQL 17。镜像已包含 Chromium、字体和表格引擎，无需在本机单独安装 Rust 或数据库。

启动后打开 [GenOffice Web](http://127.0.0.1:8931/)。下次启动只需执行最后一行；更新源码后，重新执行全部四行即可。

## 账号和成员管理

首次使用时，空数据库会显示「创建管理员」。填写邮箱，输入 **10 至 256 个字符的密码**，在「确认密码」中再输入一次，然后点击「创建管理员」。两次输入必须完全相同。没有默认账号或密码。

如果看到「登录」，说明管理员已经创建。输入邮箱和密码即可。每个账号的文件、最近使用记录和个人设置相互独立。

| 要做的事     | 操作                                                                                                                          |
| ------------ | ----------------------------------------------------------------------------------------------------------------------------- |
| 添加成员     | 首页左下角点账号 →「工作区管理」→「成员管理」→「添加成员」，填入邮箱、初始密码和确认密码，点击「创建成员」。                  |
| 允许自行注册 | 在[工作区管理](http://127.0.0.1:8931/account)勾选「开放注册」。登录页会出现「注册新账号」。默认关闭。                         |
| 修改密码     | 打开[账号页](http://127.0.0.1:8931/account) →「修改密码」，填写当前密码、新密码和确认新密码。提交成功后所有设备都要重新登录。 |
| 停用成员     | 在「成员管理」中取消勾选对应成员的「启用」，点击「保存」。该成员会退出登录，文件保留。                                        |

## 编辑和下载文件

以修改电脑上的 `report.docx` 为例：

1. 在首页点「打开本地文件」→「从本机上传并打开」，选择 `report.docx`。也可以直接把文件拖到首页。
2. 在新标签页中修改文档，点「保存」或按 `Ctrl+S`。首次保存新文件时，按提示选择工作区目录并填写文件名。
3. 回到首页的「最近使用」，点击文件右侧的「…」→「下载到本机」。也可以在文件选择窗口中点击对应文件旁的「下载」。

**保存更新的是工作区里的文件，电脑上的原件不会被覆盖。** 下次继续修改时，从「最近使用」打开已保存的版本。再次上传同名文件会得到另一份副本。

要创建空白文件，点首页顶部的「+」，选择需要的编辑器：

| 编辑器        | 常用文件               | 可以尝试                                   |
| ------------- | ---------------------- | ------------------------------------------ |
| AI Docs       | `.docx`                | 编辑段落和表格，导出 PDF。                 |
| AI Sheets     | `.xlsx`、`.csv`        | 修改公式、制作图表、打印工作表。           |
| AI Slides     | `.pptx`                | 插入图片、放映演示文稿、导出 PDF。         |
| AI PDF        | `.pdf`                 | 修改文字、整理页面、转为 Word。            |
| AI Markdown   | `.md`                  | 编写带图片和链接的笔记。                   |
| AI HTML       | `.html`                | 编辑并预览页面，导出为 DOCX。              |
| AI Whiteboard | `.whiteboard`、`.vsdx` | 绘制流程图，以图片形式插入文档或演示文稿。 |

如果新文件或放映窗口没有打开，请检查浏览器是否拦截了本站的弹出窗口。打印会打开浏览器的打印对话框。剪贴板、屏幕采集等功能需要相应的浏览器权限，建议使用本机地址或 HTTPS。

## 配置 AI 模型

管理员打开[工作区管理](http://127.0.0.1:8931/account)，在「共享 AI 模型」中填写以下内容，再点「保存模型」。

| 字段     | 填写方法                                                                                                                                                                           |
| -------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| 服务地址 | 填写兼容 OpenAI 接口的服务根地址，包含 API 前缀。假如服务运行在 Docker Desktop 宿主机的 11434 端口，可填 `http://host.docker.internal:11434/v1`。容器里的 `localhost` 指容器自身。 |
| 模型名称 | 填写该服务实际提供的模型 ID。                                                                                                                                                      |
| API 密钥 | 按服务要求填写。密钥保存在服务端，成员无需填写。更换服务地址时要重新输入密钥。                                                                                                     |

成员可以在「设置」→「AI 模型」中使用「测试连接」，或通过「添加端点」配置个人服务。打开一份文档，在 AI 面板输入「请把这份文档概括为三条要点」即可试用。本地账号用于登录 GenOffice Web，使用 Genspark 订阅服务仍需单独授权。

管理员可以在「成员管理」中设置共享模型的每日调用上限。留空表示不限，`0` 表示禁止调用。聊天、自动命名和测试连接都按发出的请求计数，服务商返回错误也会计入。清空「服务地址」和「模型名称」并保存，即可停用共享模型。

## 启停、故障排查和数据保留

| 操作           | 在仓库根目录执行                                                                       |
| -------------- | -------------------------------------------------------------------------------------- |
| 查看运行状态   | `docker compose -f packaging/docker/compose.accounts.yaml ps`                          |
| 查看最新日志   | `docker compose -f packaging/docker/compose.accounts.yaml logs --tail 50 web postgres` |
| 停止并保留数据 | `docker compose -f packaging/docker/compose.accounts.yaml down`                        |
| 再次启动       | `docker compose -f packaging/docker/compose.accounts.yaml up -d --wait`                |

- **页面打不开**：检查 `web` 和 `postgres` 是否都显示 `healthy`。`init` 只负责准备数据库凭据，完成后会正常退出。
- **端口被占用**：在仓库根目录的 `.env` 文件中添加 `GENOFFICE_PORT=8932`。以后启动或更新服务时使用下面的命令，然后访问 [http://127.0.0.1:8932/](http://127.0.0.1:8932/)。

  ```sh
  docker compose --env-file .env -f packaging/docker/compose.accounts.yaml up -d --wait
  ```

- **备份或迁移**：请一起保留四个命名卷。`pgdata` 保存账号和模型配置，`workspaces` 保存个人文档与设置，`database-key` 和 `web-key` 保存数据库凭据。需要保留数据时，**不要给 `down` 加 `-v`**。

## 单用户版

如果只想自己使用，可以从源码启动独立 Node 服务，也可以使用[单用户 Docker 镜像](../../packaging/docker/README.web.md#single-user-access-token)。单用户版使用访问令牌，文件和设置与 PostgreSQL 账号版分开。需要把已有文件带到账号版时，请先下载，再登录目标账号上传。

从源码启动需要 Node.js 22.12+、npm 10+、Rust/Cargo 和 Chrome 或 Chromium。先确认 8931 端口空闲，在项目根目录执行：

```sh
npm ci --ignore-scripts
cargo build --release --manifest-path apps/sheets/native/xlsx-engine/Cargo.toml --config apps/sheets/native/xlsx-engine/.cargo/config.toml
npm run web
```

在浏览器打开终端打印的**完整网址**，保留 `?token=…`。如果浏览器安装在非常规路径，请设置 `CHROME_PATH`。如果已有表格引擎二进制文件，可将 `XLSX_SIDECAR_PATH` 指向它，跳过 Cargo 构建。

需要通过脚本转换文档时，将示例中的 `YOUR_TOKEN` 换成终端打印的令牌。以下命令上传 `report.docx` 并将转换结果保存为 `report.pdf`。Windows PowerShell 中可用 `curl.exe`：

```sh
curl --fail --header "Authorization: Bearer YOUR_TOKEN" --data-binary @report.docx "http://127.0.0.1:8931/api/convert?to=pdf&name=report.docx" --output report.pdf
```

## 开发和验证

React + TypeScript 编辑器通过[统一接口](../../packages/api-contract/)访问[共享 Node 后端](../../packages/backend-core/)。[Web 适配器](../../packages/backend-adapter-web/)处理浏览器请求，[Electron 适配器](../../packages/backend-adapter-electron/)把桌面壳接到同一套服务。

- `npm run web:package` 生成 `dist/web`。复制到系统和处理器架构相同的机器后，在复制出的目录中运行 `npm start`。
- `npm run web:audit` 核对接口注册。打包后运行 `npm run web:verify`，验证编辑器、文件传输和格式转换。
- 安装项目依赖并准备好 Chrome 或 Chromium 后，运行 `node tools/smoke-workspace-accounts.mjs genoffice-web:accounts`，使用独立测试数据库验证账号版镜像。

[Docker 部署说明](../../packaging/docker/README.web.md) · [后端架构](../backend-architecture.md) · [许可证](../../LICENSE) · [第三方声明](../../NOTICE)
