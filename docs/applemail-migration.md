# Apple Mail CLI 迁移到 Outlook CLI

在项目目录运行 `node bin/outlook.mjs`。下表列出可迁移的工作流和数据来源，全部只读本机数据。

| 工作流 | Outlook CLI | 来源 |
|---|---|---|
| 跨目录候选检索、当日报告、批量取信 | `context-bundle`、`today-bundle`、`messages-bundle` | 本地已验证的 Outlook 缓存 |
| 更多目录和未读筛选 | `stores`、`folders`、`messages --unread true` | 本地目录和 Osa 未读观察 |
| 追溯会话、持续监控、分拣任务 | `conversation`、`delta-bundle`、`task-bundle` | 本地固定快照及可重复使用的检查点 |
| 运行附件摘要或一次导出整封邮件的附件 | `attachment-text`、`download-all` | 本地 Outlook 缓存 |
| 把整封邮件存成 .eml 文件 | `save-eml` | 本地 Outlook 缓存 |
| 按语义查找正文 | `semantic sync`、`semantic search`、`semantic status` | 本机模型与可验证的缓存正文 |
| 一次读取 50 封邮件与指定附件，查询和导出证据 | `knowledge bundle`、`knowledge sync/search/read/source/export` | 本地缓存派生文本、私有索引与 SHA-256 |
| 查看日历和日程 | `calendar status/calendars/agenda` | 已授权的 macOS EventKit |

跨目录查询按 `received_at` 和新加坡时区筛选。邮件缓存范围与分页规则见 [macOS 批量工具](macos.md#跨目录查询与批量读取)。附件文字、邮件往来和增量读取也可通过 MCP 工具 `outlook_attachment_text`、`outlook_conversation`、`outlook_delta_bundle` 调用，其余命令通过 CLI 调用。

## 账户目录和未读

通过 `stores` 和 `folders` 找到已验证的邮箱和联机存档目录，包括有本地证据的草稿、垃圾邮件和已删除项。`all` 跳过已删除和垃圾邮件，需要时用 `--folder deleted` 或目录 ID 显式查询。

```sh
node bin/outlook.mjs messages --folder inbox --unread true --limit 25
node bin/outlook.mjs context-bundle --folder all --unread true --limit 100
```

未知未读状态会从筛选结果排除，并计入 `unread_unknown_count`。完整结果（`detail: "full"`）中每封邮件的 `unread_evidence.observed_at` 是最新通过校验的本地观察时间。

## 会话、增量与任务

```sh
node bin/outlook.mjs conversation --json '{"id":"<local_id>","folder":"all","subject_fallback":false}'
node bin/outlook.mjs delta-bundle --json '{"folder":"inbox"}'
node bin/outlook.mjs delta-bundle --json '{"folder":"inbox","since":"<checkpoint>"}'
node bin/outlook.mjs task-bundle --json '{"folder":"inbox","preset":"unread","limit":25}'
```

三个工作流都支持 `folder`、`include_subfolders`、`from_date`、`to_date` 和 `scan_limit`。默认最多扫描 5,000 封。`conversation` 用可验证的 Message-ID 及从 HxStore 解析的关联 ID 串起会话，主题匹配会标为回退。可设 `include_body:true` 读取首批最多 25 封的缓存正文。

`delta-bundle` 返回新增邮件、元数据变更及从同一范围的本地快照消失的邮件。首次读取用 `added` 返回基线。扫描完整时才返回新 `checkpoint`；后续传 `since` 时保留同样的目录、子目录和日期条件。本地消失可能源于移动、缓存淘汰或同步变化，服务器删除状态需要独立证据。任务预设为 `actionable`、`risk`、`unread` 和 `folder-summary`；前两种按主题或已有预览中的明确措辞列出命中理由。

## 本地附件

```sh
node bin/outlook.mjs attachments --id '<local_id>'
node bin/outlook.mjs download-all --id '<local_id>' --out-dir './downloads'
node bin/outlook.mjs attachment-text --id '<local_id>' --index 1 --max-chars 8000
```

输出目录需已存在。批量下载逐个检查大小和 SHA-256，保留原有文件，并逐个返回 `downloaded` 和 `errors`。`complete` 表示本批已列出文件的导出结果，`attachments_complete` 表示后端能否证明附件清单完整。每封最多处理 100 个附件，单文件最多 10 MiB，批次最多 100 MiB。

文本提取支持纯文本、PDF、DOCX 和 XLSX。PDF 需本机有 `pdftotext`，扫描件需另行 OCR。Office 格式需要本机 Python 3 和标准库。输出中的 `truncated` 表示文本达到限额。

## 本地语义检索

```sh
node bin/outlook.mjs semantic sync --json '{"folder":"all","from_date":"2026-11-01","scan_limit":250}'
node bin/outlook.mjs semantic search --json '{"query":"下月的预算审批需要谁确认","limit":10}'
node bin/outlook.mjs semantic status
```

macOS 默认用 Apple NaturalLanguage 的离线句向量。需可用的 Swift 工具链。`OUTLOOK_APPLE_EMBEDDING_LANGUAGE` 默认 `zh-Hans`，也可设为 `en`。如选择 `OUTLOOK_EMBEDDING_PROVIDER=ollama`，设置 `OUTLOOK_EMBEDDING_MODEL` 为已安装的本地模型。Ollama 必须运行在 HTTP 回环地址，并关闭云功能。索引保存在所属服务状态目录的 `semantic` 子目录，记录快照、模型身份、正文哈希和向量。正文原文不写入语义索引。[Ollama 本地向量接口](https://docs.ollama.com/api/embed)

每次 `sync` 可选收件箱、已发送、全部已验证目录或指定 ID，最多扫描 500 封。一个状态目录保留一份当前范围的索引。结果明确区分完整正文、截断、缺失和无法验证。搜索返回前会复核候选正文。快照、范围或模型变化后，使用相应范围重新同步。

## 邮件与附件知识库

```sh
node bin/outlook.mjs knowledge bundle --json '{"ids":["<local_id>"],"attachment_requests":[{"id":"<local_id>","index":1}]}'
node bin/outlook.mjs knowledge sync --json '{"ids":["<local_id>"],"semantic":true}'
node bin/outlook.mjs knowledge search --json '{"query":"预算审批","kind":"all","mode":"hybrid"}'
node bin/outlook.mjs knowledge source --json '{"archive_id":"<archive_id>"}'
node bin/outlook.mjs knowledge export --json '{"ids":["<archive_id>"],"out_dir":"./exports"}'
```

`bundle` 和 `sync` 每次最多接受同一快照的 50 封邮件及 25 个明确指定的附件。正文和附件共享 `text_budget_chars`，默认 60,000 UTF-16 字符。`sync` 将已选证据写入服务状态目录的私有 `knowledge` 索引。设置 `semantic:true` 为可用文本建立 Apple 本地向量。搜索支持 `literal`、`semantic`、`hybrid`，可限定 `kind` 为 `mail` 或 `attachment`。

`status` 显示索引大小、快照和覆盖范围，`read` 读取索引记录。导出为带 SHA-256 的派生证据 JSON，保留来源、快照、缺失和截断状态；本地 Outlook 缓存无法提供字节级原始 RFC 822 邮件。输出目录需已存在。

## 只读日历

```sh
node bin/outlook.mjs calendar status
node bin/outlook.mjs calendar authorize
node bin/outlook.mjs calendar calendars
node bin/outlook.mjs calendar agenda --json '{"date":"2026-11-25","time_zone":"Asia/Singapore"}'
```

连接的是当前用户的 macOS 日历数据。Outlook 账户的日程需已同步到 macOS Calendar。首次授权需在有图形会话的 Mini 上运行 `calendar authorize` 并授予完整日历访问；普通查询遇到权限缺失时会返回 `CALENDAR_AUTH_REQUIRED`。日程支持精确的 `calendar_ids`、日期范围、重复和全天事件、分页，以及显式开启的 `include_details`。

Apple Mail CLI 中标记已读、旗标、移动、草稿和发送这类写操作不迁移：本工具只读本机缓存，需要时在 Outlook 中手动完成。

## 在 Tailscale 内复用 Apple Mail 的 agent 配置

在 Outlook 所在 Mac 上运行 `node bin/outlook.mjs mcp --profile search` 可启动兼容的 stdio 服务。它公开原名 `applemail_context_bundle`、`applemail_tool_search`、`applemail_tool_call`。保留 agent 原来的 MCP server 名称即可保留带命名空间的工具名。两套服务同时注册时，各用一个 server 名称。普通 `mcp` 命令继续提供原生 Outlook 工具。Windows 上不提供这套兼容工具，使用普通 `mcp` 命令。

部署在 Mac mini 上时，Outlook MCP 随 macOS 用户登录自动启动。用户 LaunchAgent `com.outlook-cli.reader` 负责启动和恢复读信进程，`com.outlook-cli.remote-mcp` 负责监听私有 Unix socket，并为每个连接启动独立的 MCP 会话。两者均通过 `~/Applications/Outlook MCP Host.app` 运行。可用 `node bin/outlook.mjs status` 查看共享读信进程。

远端 agent 继续通过 Tailscale SSH/stdio 访问 mini。远端命令为 `~/.local/bin/outlook-mcp`。仍使用旧 router 和旧地址的客户端可沿用原配置。旧地址 `~/.applemail-cli/mcp.sock` 现在链接到 `~/.outlook-cli/mcp.sock`。Apple Mail MCP 的 LaunchAgent 已停用。

仓库中的 [启动配置模板和 SSH 入口](../macos/remote-mcp/) 对应上述部署。使用前，将 plist 模板中的 `@HOME@`、`@CHECKOUT@`、`@NODE@` 和 `@PYTHON@` 替换为本机用户目录、仓库目录、Node 和 Python 3.11+ 的绝对路径，并核对 `OUTLOOK_MAC_PROFILE`。用 `swiftc macos/mcp_host.swift -o OutlookMCPHost` 编译宿主，将可执行文件放在 `~/Applications/Outlook MCP Host.app/Contents/MacOS/`，将填好的 `Info.plist` 放在 `Contents/` 下，再用 `codesign --force --sign - "$HOME/Applications/Outlook MCP Host.app"` 签名。创建权限为 0700 的 `~/.outlook-cli`，将两个 LaunchAgent 模板保存为 `~/Library/LaunchAgents/` 下对应的 `.plist`，分别用 `launchctl bootstrap "gui/$(id -u)" <plist路径>` 加载。将可执行的 `outlook-mcp` 放入 `~/.local/bin/` 即可供 SSH 调用。

现有读信流程可直接使用原参数。例如先用 `applemail_context_bundle` 传 `{"mode":"metadata","inboxOnly":true,"limit":5}`，再用 `applemail_tool_call` 传 `{"tool":"applemail_read","arguments":{"id":"<刚返回的 Outlook ID>"}}`。目录、邮件、附件、游标和知识库记录都要使用相应 Outlook 查询返回的值。Apple Mail 中单独保存的 preset 需要展开成目录和日期等筛选条件。

- `knowledge_search`、`knowledge_status`、`knowledge_read`、`knowledge_source` 使用 Mac 上的 Outlook 私有归档。可用原生 `knowledge sync` 纳入指定邮件和附件。归档覆盖取决于纳入的记录，有正文缺失或截断时保留原始状态。Apple Mail/personal-kb 的账户 ID 和产品标签没有对应的 Outlook 索引字段。
- `semantic_search`、`semantic_status` 查询 Outlook 本地向量索引。邮箱快照变更后，先在 mini 的项目目录运行 `node bin/outlook.mjs semantic sync --json '{"folder":"all","scan_limit":100}'`，再重试检索。结果附带扫描范围和正文覆盖信息。
- `calendar_status`、`calendars`、`agenda` 通过 Outlook 自己的 EventKit helper 读取 macOS 日历。远端查询使用 Outlook MCP Host 的权限。在 mini 上运行以下命令可申请该宿主的日历权限，随后通过 MCP 查询 `calendar_status` 应显示 `fullAccess`。

  ```sh
  open -n -a "$HOME/Applications/Outlook MCP Host.app" --args authorize-calendar
  ```
