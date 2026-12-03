# Outlook CLI

让本机 Agent 通过统一的 **CLI 和 MCP** 读取 Windows、macOS 上的 Outlook 邮件。支持邮件检索、中文正文读取、附件下载，以及按日期查询。

**只读。** Outlook 负责登录和同步，本工具只读取本机已同步的邮件，不标记已读、不移动、不发送，也不连接任何云端邮件接口。本地附件与语义检索在本机处理。[Apple Mail 迁移对照和配置](docs/applemail-migration.md)

> **v0.4.1** 支持 Windows 和 macOS。Windows 可下载安装包，macOS 运行一条安装命令。

## 项目背景

希望让本机 Codex 和其他 Agent 帮忙查找邮件、总结当天工作、阅读正文及附件，同时复用 Outlook 已登录、已同步的本地数据。

项目最初在 Windows 上通过经典 Outlook COM 和本地 OST/PST 文件读取邮件，后来增加 macOS Outlook 缓存读取器，并统一 CLI 与 MCP 接口。Agent 使用同一套工具，服务根据操作系统选择读取方式。

Mac 读取器重点解决中文主题解码、邮件与正文和附件的准确关联，以及各文件夹的归属识别。无法可靠关联的内容会明确报告缺失或未关联，不按相似主题猜测正文。

```text
Codex / 其他 Agent / 命令行
          │
     CLI 或 MCP
          │
     本机后台服务
          │
   ┌──────┴──────┐
 Windows       macOS
 COM / OST/PST  HxStore + Osa 缓存证据
```

## 支持范围

| 项目 | Windows | macOS |
|---|---|---|
| 读取来源 | 经典 Outlook COM，默认按需启动；启动失败时明确提示并尝试本地 OST/PST | Outlook 已同步到本机的 HxStore 缓存；Outlook 没开时在后台自动打开并提示结果可能不是最新 |
| 文件夹 | 原有 COM / OST/PST 后端可见目录 | 本地记录能认出的全部邮箱和联机存档目录，包括草稿、垃圾邮件、发件箱和自建目录 |
| 已删除邮件 | 原有后端支持；需要时显式选择目录 | 需要时显式选择目录；`all` 和不指定目录的搜索跳过已删除和垃圾邮件。归属不明的邮件不返回 |
| 日期筛选 | 接收时间 `received_at` | 接收时间 `received_at`（验证后的 `LastDeliveryTime`） |
| 正文 | 分页文本读取，视后端支持 HTML | 中文文本提取与分页，`--format html` 返回缓存的 HTML 原文；缺失状态明确返回 |
| 搜索 | 主题、发件人，可选正文 | 主题、发件人，可选本地完整正文 |
| 跨目录与批量读取 | 按文件夹读取当前邮件，支持收件箱和已发送一起查 | 从本机缓存快照查询和批量读取 |
| 附件 | 普通文件附件，单个最大 10 MiB | 可可靠关联的缓存附件，单个最大 10 MiB |

`today` 和 `search` 每次查询一个文件夹。需要同时查看子目录时，可使用跨目录批量命令。Linux 可运行协议和合成缓存测试，暂不提供实际邮箱后端。

## 安装

给另一名 Agent 安装或接入，请直接转发 [Agent 安装与使用指南](docs/agent-install-guide.md)，包含同机服务复用、Windows/macOS 源码安装、MCP 验收和可复制的任务说明。

**按默认用户目录安装和使用，无需管理员权限。** Windows 安装包使用当前用户目录和专用 Node.js；macOS 源码应放在自己的用户目录，无需 `sudo`。Mac 首次安装 Node.js、Python 是否需要管理员密码取决于所选安装方式。Windows COM 服务应与 Outlook 使用同一用户和权限级别，建议均以普通用户运行；企业电脑的访问、下载和脚本策略仍需遵循。

### macOS：一条命令安装

准备：Node.js **22+**、Python **3.11+**（macOS 自带的 3.9 不够，可用 `brew install python` 安装），以及已经登录并同步邮件的 Outlook。在终端运行：

```sh
curl -fsSL https://raw.githubusercontent.com/guanglinhuang99/outlook-cli/main/install-mac.sh | sh
```

脚本把项目放到 `~/outlook-cli`（可用 `OUTLOOK_CLI_DIR` 改），检查 Node.js、Python 和 Outlook，安装依赖，启动服务并确认能读到邮箱，最后生成 `mcp-config.local.json` 并验证 MCP 接入。缺什么会直接说明怎么补。这条命令总是安装到 `~/outlook-cli`（或 `OUTLOOK_CLI_DIR`），与在哪个目录运行无关；那里已有的旧版本会自动更新，有本地改动或不在 main 分支时保留原样。要使用某个已有源码目录，运行 `sh <目录>/install-mac.sh`。重复运行可用于更新和重新检查。默认端口 17379 被其他程序占用时，脚本会给出换端口的重装命令（设置 `OUTLOOK_LOCAL_PORT` 和单独的 `OUTLOOK_LOCAL_STATE_DIR`），生成的 MCP 配置会带上这两个设置。

服务会自动找到本机 3.11 及以上的 Python，包括 Homebrew 安装在默认路径之外的版本；也可用 `OUTLOOK_MAC_PYTHON` 指定。手动安装：

```sh
git clone --branch main https://github.com/guanglinhuang99/outlook-cli.git
cd outlook-cli
npm ci --ignore-scripts

node bin/outlook.mjs start
node bin/outlook.mjs health
node bin/outlook.mjs today --folder inbox --limit 25
```

`start` 启动后台服务，`health` 检查邮件后端。Mac 首次建立邮件头、目录和接收时间索引仍需扫描本地缓存，但不会预先复制全部历史正文；正文在 `read` 或显式启用 `search_body` 时按需校验并保存，后续分页和搜索复用已保存内容。后续命令在项目目录执行；也可使用 `sh outlook.sh` 代替 `node bin/outlook.mjs`。

默认自动发现唯一的 Outlook profile。存在多个 profile 时，先显式设置再启动：

```sh
export OUTLOOK_MAC_PROFILE='/absolute/path/to/Outlook profile'
node bin/outlook.mjs start
```

若服务已运行，应使用 `restart` 应用环境变量变更。自定义 Python、缓存路径及原生 Python MCP 用法见 [macOS 说明](docs/macos.md)。

### Windows：安装包

1. 在 [Releases](https://github.com/guanglinhuang99/outlook-cli/releases) 下载 `outlook-local-0.4.1-setup.zip`，解压全部文件。
2. 双击 `install.cmd`，默认安装到 `%LOCALAPPDATA%\OutlookLocal`，无需管理员身份。
3. 安装器会准备专用 Node.js、依赖和 OST/PST 解析器，并生成启动入口和 MCP 配置。
4. 在安装目录运行 `outlook.cmd health` 检查后端，双击 `Setup-MCP.cmd` 查看接入说明，`Test-MCP.cmd` 验证连接。

安装包提供 `today` 命令和 13 个 MCP 工具。安装需要联网获取锁定的 npm 依赖，详见 [Windows 安装说明](INSTALL-WINDOWS.md)。

### Windows：从源码安装

准备：Git、Node.js **24+**、Windows PowerShell **5.1**，以及已配置的经典 Outlook 或支持的本地 OST/PST 文件。

```powershell
git clone --branch main https://github.com/guanglinhuang99/outlook-cli.git
cd outlook-cli
npm ci --ignore-scripts
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\scripts\setup-reader.ps1

.\outlook.cmd start
.\outlook.cmd health
.\outlook.cmd today --folder inbox --limit 25
```

默认优先连接已运行的经典 Outlook；未运行时按需启动 Outlook 并初始化默认配置，再通过 COM 读取。首次查询（包括 `health`）可能启动 Outlook、出现登录或配置提示，返回结果不保证同步已经完成。服务不会主动关闭 Outlook。

`--backend local` 始终直接读取本地 OST/PST，不连接或启动 Outlook。默认 `auto` 模式在明确启动失败时尝试离线读取，结果会包含 `fallback_reason`、`fallback_message`、`warnings` 和 `data_scope: cached_only`；启动超时、Outlook 忙或普通读取错误会明确报错，不自动降级。`--backend com` 始终使用 COM，失败即报错。若要禁用按需启动，在启动服务前设置 `OUTLOOK_AUTO_START=0`；已运行的服务需重启。新版 Windows Outlook 不支持此 COM 后端，其自身缓存也不属于本项目 OST/PST 后端的支持范围。

COM 服务应与 Outlook 使用相同的 Windows 用户、交互式会话和权限级别。手动指定 OST/PST、安装参数和本地模式限制见 [详细参考](docs/usage-reference.md)。

## 日常使用

单封和单目录的 `node bin/outlook.mjs` 命令在两个平台通用。Windows 也可换成 `.\outlook.cmd`。成功结果为 JSON；错误写入 stderr，退出码非零，并带 `next_step` 说明下一步该怎么做。

邮件列表、搜索、读信和批量结果默认是精简版：只保留选邮件、读邮件需要的字段；异常状态、未完成标记和非零计数照常返回，值为 false 的标记和为 0 的计数省略。需要诊断字段（人员、接收时间、目录的验证证据，快照和覆盖说明）时，加 `--detail full`，MCP 传 `"detail": "full"`。命令行输出到终端时带缩进，被程序读取时为单行 JSON。

### 今天和最近的邮件

```sh
# 今天：收件箱与已发送分别查询
node bin/outlook.mjs today --folder inbox --limit 25
node bin/outlook.mjs today --folder sent --limit 25

# 最近的邮件元数据
node bin/outlook.mjs messages --folder inbox --limit 20

# 指定日期
node bin/outlook.mjs today --date 2026-10-20 --folder inbox
```

“今天”按 `Asia/Singapore` 的零点至次日零点计算。Windows 和 Mac 均按接收时间 `received_at` 筛选。Mac 使用本地 Outlook 的 `LastDeliveryTime`（最后投递时间），并与原始时间戳交叉核对；发送时间仅作为独立字段返回。缺少或存在冲突的接收时间不会用发送时间替代：日期筛选排除这些记录，并通过 `received_time_unknown` 和 `date_filter_incomplete` 提示覆盖不完整。翻页时传回第一页的 `date` 和 `next_offset`，避免跨午夜切换日期。

### 查找邮件并阅读正文

```sh
node bin/outlook.mjs search --folder inbox --query '项目' --limit 25
node bin/outlook.mjs search --folder inbox --person '张三' --person-role any --limit 25
node bin/outlook.mjs search --folder sent --query '预算' --person 'li@example.com' --person-role to --limit 25
node bin/outlook.mjs read --id '<message_id>' --max-chars 20000
# 需要发送时间、邮件编号和每位收件人的邮箱地址时加 --headers true（Windows 会慢一些）
node bin/outlook.mjs read --id '<message_id>' --headers true

# 正文未读完时，使用返回的 body.next_offset 继续
node bin/outlook.mjs read --id '<message_id>' --body-offset 20000 --max-chars 20000
```

将示例占位符替换成响应中的真实 ID。检索结果的 `next_offset` 非空时，保持原筛选条件并用 `--offset` 继续；空白页不代表检索结束。Mac 的未读筛选仅匹配本地已验证的状态。正文搜索需显式设置 `--search-body true`，并按 `fulltext.pending` / `body_search_incomplete` 处理索引状态。正文默认以文本返回，`--format html` 返回网页格式原文。

### 跨目录检索和批量读取

```sh
node bin/outlook.mjs context-bundle --folder all --query '预算' --mode metadata
node bin/outlook.mjs messages-bundle --id '<message_id_1>' --id '<message_id_2>'
node bin/outlook.mjs today-bundle --folder inbox --mode context --limit 10
```

`context-bundle` 默认只读元数据。`today-bundle` 默认返回有预算限制的正文。`messages-bundle` 接受最多 25 个邮件 ID。macOS 批量读取使用同一缓存快照中的 ID。Windows 的 `all` 查询默认存储的收件箱和已发送及其子目录，翻页时以当时的文件夹内容为准。日期筛选按新加坡时区的接收时间。继续翻页时传回 `next_cursor` 并保留筛选条件。[详细用法](docs/usage-reference.md#跨目录查询与批量读取)

### 读取收件箱、已发送下的全部子目录

```sh
node bin/outlook.mjs stores
node bin/outlook.mjs folders --folder '<root_id>'
node bin/outlook.mjs folders --folder '<folder_id>'
node bin/outlook.mjs messages --folder '<folder_id>' --limit 25
```

从 `stores` 返回的 `root_id` 开始，逐级调用 `folders`，对每个目标目录调用 `messages`、`today` 或 `search`。目录列表和邮件列表都需要跟随 `next_offset`，直到为 null。多账户无法唯一确定 `inbox` / `sent` 时，使用明确的文件夹 ID。

搜索支持关键词 `query` 和相关人员 `person`，至少填一个；同时填写时两个条件都必须满足。`person_role` 可选 `any`（默认）、`sender`（发件人）、`to`（收件人）、`cc`（抄送人），按姓名或邮箱做大小写不敏感的字面子串匹配，返回 `matched_person_roles`。人员不会从正文中猜测。查看每页的 `person_search_incomplete`：本地未保存收件人等证据时，未命中不等于该人员没有相关邮件。

Mac 支持从 HxStore 本地人员对象读取真实姓名和邮箱，补充 Osa 日志中被脱敏的 To/Cc，并校验邮件和角色归属。完整结果中的 `participants_status` 和 `participants_evidence` 区分本地验证通过、部分结果及冲突；未缓存或未知格式仍可能缺失。升级后重新连接 MCP 并刷新索引即可生效，无需任何云端邮件接口，原始邮件始终只读。

搜索性能：Mac 在常驻进程中复用已验证索引，仅复制返回页；用 Python 标准库 SQLite 持久保存 Osa 日志的解析元数据，重启后也可复用未变化的日志，仍检查完整日志清单和接收时间，正文按需读取。无需额外安装数据库服务，SQLite 文件位于程序自己的私有状态目录。Windows COM 搜索复用已经读取的发件人信息，单封读取复用附件集合；离线 OST/PST 搜索复用同一次读取的结果。两端均保留接收时间筛选及原始邮件只读行为。实际耗时取决于邮箱规模和后端，Mac 的测量不能代表 Windows 性能。

关键词默认查主题、发件人和 Mac 已有摘要，不展开正文。Mac 和 Windows 都可显式启用 `--search-body true`，搜索纯文本正文，命中时返回 `body_snippet`。支持中文单字、双字及更长的字面关键词。索引查询对三字符及以上使用 FTS5 trigram，一、二字符在筛选后的正文中匹配。先按文件夹、接收时间及人员条件筛选，不修改原始邮件或已读状态，附件内容不纳入索引。

Windows COM 正文搜索默认使用自动策略（`--com-body-mode auto`，也可省略）：没有数据库时，首次直接扫描，`fulltext.engine=direct-scan`、`index_state=deferred`、`indexed=0`，已检查正文数看 `evaluated`。首次返回前校验全部候选，随后仅在内存中暂存一页已校验、具有可靠版本标识的完整正文，最多 30 秒；不启动后台建库。下一次正文查询才按需建立私有 SQLite 索引，新扫描确认版本相同的正文可直接写入，变化、过期或缺失的正文重新读取。已有数据库则直接走增量索引，未变化正文可跨查询、跨服务重启复用。

显式 `--com-body-mode direct` 每次直接扫描，不访问数据库；`--com-body-mode indexed` 首次立即建索引。CLI/MCP JSON 对应 `com_body_mode: "auto" | "direct" | "indexed"`。三种策略均保留摘要、人员筛选、分页、不完整状态及返回前的版本、位置、下载状态校验；`indexed=0` 不表示搜索未完成。

`com_body_mode` 只作用于 Windows COM，其他后端忽略它。离线 OST/PST 保持原有索引方式，文件未变化时复用；目前解析器没有可靠的逐邮件变更标识，文件变化后会保守重校验本次候选正文，避免漏掉刚补下载的内容。Windows 索引模式使用 Node 内置 SQLite，无需另装数据库或 Python；Windows 源码运行需 Node 24+，Windows 安装器附带的 Node 24 已满足要求。

索引数据库上限 512 MiB。Windows 每次请求按每批 50 个候选项目连续扫描，直到凑满 `limit`、达到 `scan_limit` 或用完 30 秒，不再返回大量空页；只允许收件箱、已发送及其子目录，排除已删除；共享接口每次查询一个文件夹，子目录需逐级遍历。首次正文读取受时间及大小预算限制：`retry_required=true` 时保持**本页原参数**重试；完成后才按 `next_offset` 翻页。检查 `fulltext` 与 `body_search_incomplete`，正文缺失、截断、格式不支持或索引错误均不能视作完整的无匹配结果。Mac 的 pending 重试与原生接口说明见下文。两平台均按接收时间筛选，不用发送时间作为增量水位；结果不代表服务器上的完整邮箱。
```sh
node bin/outlook.mjs search --folder inbox --query '预算' --search-body true
# 对同一范围反复查询时，可显式启用索引
node bin/outlook.mjs search --folder inbox --query '预算' --search-body true --com-body-mode indexed
```

Mac 原生 `outlook_local_search` 的 JSON 参数：

```json
{"query":"预算","field":"all","search_body":true,"limit":20}
```

已安装 Mac 原生 MCP 的 agent 可优先用 `outlook_local_digest` 读取日报/周报材料：精简邮件字段、按完整正文哈希去重，并用内容版本只返回变化的邮件。它保留缺失、截断、人员验证状态和每封邮件的独立身份；不自动生成 AI 摘要。调用和增量检查方法见 [Mac 精简读取说明](docs/macos.md#周报日报的精简读取)。共享 Node/Windows 工具接口不变。

Mac 原生 MCP 使用 `outlook_local_search`，例如 `{"query":"预算","field":"all","search_body":true,"person":"张三","person_role":"any","from_date":"2026-10-01","limit":20}`。不指定 `folder_id` 时覆盖已验证的全部目录，跳过已删除和垃圾邮件；指定后默认含子目录。原生分页使用 `next_cursor`，共享 CLI/MCP 使用 `next_offset`。原生 `complete` 仍表示分页是否结束；正文索引状态单独看 `body_search_incomplete` 和 `fulltext`，pending 大于 0 时先重复第一页。

Mac 公开本地记录能认出的邮箱和联机存档目录；已删除和垃圾邮件只在显式选择时查询。个别目录在本地记录里认不出类型时，`--folder drafts` 等别名返回 `FOLDER_UNAVAILABLE`，可用 `folders` 找到目录 ID 后查询。目录名可能被 Outlook 脱敏。邮件 ID 属于具体后端和缓存快照，失效时重新检索获取。

### 复制邮件为 MSG 文件（Windows）

无需 Codex 或 Node.js：双击 `Start-MailCopy.cmd` 启动后台监听，`Status-MailCopy.cmd` 查看状态，`Stop-MailCopy.cmd` 停止。也可打包为独立 ZIP，见 [独立版说明](docs/mailcopy-standalone.txt)。

运行 `.\outlook.cmd clipboard start` 后，在经典 Outlook 邮件列表中选中邮件并按 **Ctrl+C**，程序会自动保存 MSG（保留邮件及其内嵌附件），并将文件放入剪贴板，供 WorkBuddy 等应用测试 **Ctrl+V**。目标应用是否支持文件粘贴和 MSG 解析需要实际验证。

使用 `.\outlook.cmd clipboard status` 查看导出路径与错误，`.\outlook.cmd clipboard stop` 停止监听。无需启动邮件查询服务。导出文件保存在独立目录，不会自动删除。操作步骤与限制见 [剪贴板桥接说明](docs/clipboard-bridge.md)。

### 查看与下载附件

```sh
node bin/outlook.mjs attachments --id '<message_id>'
node bin/outlook.mjs download --id '<message_id>' --index 1 --out './report.xlsx'
node bin/outlook.mjs download-all --id '<message_id>' --out-dir './downloads'
node bin/outlook.mjs attachment-text --id '<message_id>' --index 1 --max-chars 8000
node bin/outlook.mjs save-eml --id '<message_id>' --out-dir './exports'
```

`save-eml` 把整封邮件存成 `.eml` 文件，任何邮件程序都能打开，可交给其他程序处理或存档。文件按邮件标题命名，包含发件人、收件人、发送时间、文本和网页两种正文，以及本机能读到的附件（合计最多 100 MiB）。Outlook 不保留可读取的原始邮件，所以邮件头是按邮件信息重新生成的；正文或附件不在本机时照样保存，并在 `errors` 里列出缺了什么。附件序号从 1 开始。下载自动分块并校验 SHA-256，拒绝覆盖已有文件。Windows 附件列表里的大小是 Outlook 登记的大小（含少量附件属性），比实际文件略大；下载结果里的 `size_bytes` 是实际文件大小。只支持可读取的普通文件附件；Mac 附件列表可能不完整，列表为空不证明原邮件没有附件。

### 管理后台服务

```sh
node bin/outlook.mjs status
node bin/outlook.mjs health
node bin/outlook.mjs restart
node bin/outlook.mjs stop
```

`status` 检查服务是否在线，`health` 检查邮箱后端是否可用。机器重启或注销后无需手动启动：MCP 和查询命令发现服务未运行时会自动启动它；Windows 安装器也可选登录自启。

## 接入 Codex 和其他 Agent

### 通用 MCP 配置

先启动后台服务，然后生成本机配置：

```sh
node bin/outlook.mjs start
node bin/outlook.mjs mcp-config
```

将输出的 `mcpServers.outlook-local` 条目合并到支持此配置格式的客户端中，保留已有 MCP 设置。配置会包含本机 Node、入口脚本和状态目录的绝对路径，不含访问令牌。配置表单型客户端则填写对应的 command、args 和 env。

```json
{
  "mcpServers": {
    "outlook-local": {
      "command": "/absolute/path/to/node",
      "args": ["/absolute/path/to/outlook-cli/bin/outlook.mjs", "mcp"],
      "env": {
        "OUTLOOK_LOCAL_STATE_DIR": "/absolute/path/to/service-state"
      }
    }
  }
}
```

上面仅为格式示例，请使用 `mcp-config` 的实际输出。每个 Agent 启动自己的 stdio 适配器，共享本机后台服务。

### Codex CLI

用 `mcp-config` 输出中的实际路径注册，状态目录必须与后台服务一致：

```sh
codex mcp add outlook-local --env OUTLOOK_LOCAL_STATE_DIR=/absolute/path/to/service-state -- /absolute/path/to/node /absolute/path/to/outlook-cli/bin/outlook.mjs mcp
codex mcp list
```

路径含空格时加引号。注册后重新连接客户端或开启新的 Codex 会话，以加载工具。Windows 同样使用生成配置中的 Windows 绝对路径。

### 提供给 Agent 的工具

| 工具 | 用途 |
|---|---|
| `outlook_health` | 检查后端及缓存状态 |
| `outlook_stores` | 列出邮箱存储和根目录 ID |
| `outlook_folders` | 列出直接子目录 |
| `outlook_messages` | 分页列出邮件元数据 |
| `outlook_today` | 列出指定文件夹今天或指定日期的邮件 |
| `outlook_search` | 检索指定文件夹 |
| `outlook_read` | 读取邮件与分页正文 |
| `outlook_attachments` | 列出附件 |
| `outlook_read_attachment` | 分块读取附件内容 |
| `outlook_context_bundle` | 一次跨目录检索元数据，按需读取该页正文 |
| `outlook_today_bundle` | 一次列出并读取今天或指定日期的同一页邮件 |
| `outlook_messages_bundle` | 批量读取选中的邮件和可用正文 |

可向 Agent 提出这样的请求：

> 请读取今天收件箱、已发送及其全部已知子目录的邮件，逐目录翻页，阅读可用正文后总结主要事项和待办。说明日期依据、缓存缺失和未覆盖范围，不修改邮件。

本项目负责提供数据，归纳和总结由调用它的 Agent 完成。也支持带令牌认证的本机 Streamable HTTP MCP，见 [详细参考](docs/usage-reference.md)。

## 数据与使用边界

- **本地缓存不等于完整邮箱。** 未同步或无法可靠关联的正文、附件不能保证读取；快照时间也不等于服务器同步时间。
- Mac 会在独立私有目录写入索引、正文快照及附件导出，原始 Outlook 缓存只读。默认位于 `~/Library/Caches/outlook-cli/`；不要上传这些数据或服务令牌。
- Mac 列表先按接收时间和文件夹筛选，不按发送时间提前裁剪，因此早先发送、后来投递的邮件仍能进入对应接收日期。列表中的正文待读取状态不代表正文缺失；首次读取才确认可用性。首次读取前源正文变化时会要求刷新，避免将变化后的内容错误关联到旧快照。
- Mac 缓存格式并非微软公开稳定 API，其他 Outlook 版本可能不兼容。服务保留一份当前压缩邮箱容器，刷新构建期间还需一份新容器的可用空间（容器部分通常为一份、峰值两份），另需索引、按需正文和附件空间。当前没有正文缓存总字节配额。源容器更新后旧快照 ID / 游标失效，应重新检索。
- 服务默认仅监听 `127.0.0.1` 并使用令牌认证，适用于本机 Agent。Windows 安装时可用 `-RemotePort` 打开 Tailscale 内网接入：只在本机 Tailscale 地址上提供 MCP，需单独的访问口令，局域网和公网连不上，见 [详细参考](docs/usage-reference.md#tailscale-内网接入windows)。
- Windows、macOS、Linux 自动化检查覆盖协议和合成测试。项目文档还记录了 Windows COM 真实邮箱测试和 Mac 真实缓存测试。

升级到接收时间筛选版本后，请运行 `node bin/outlook.mjs restart` 重新加载读取器并刷新索引。原生 Python MCP 用户需更新源码并重启对应客户端。

## 常见问题

| 现象 | 处理方式 |
|---|---|
| `status` 正常但无法读取 | 执行 `health`，检查邮箱后端；首次 Mac 索引需要等待 |
| Mac profile 不唯一 | 设置 `OUTLOOK_MAC_PROFILE` 后重新启动服务 |
| `FOLDER_AMBIGUOUS` | 通过 `stores` → `folders` 获取明确目录 ID |
| 正文或附件缺失 | 检查返回的状态和诊断，确认 Outlook 已同步；不要把缺失当成空内容 |
| Mac 返回 `PYTHON_VERSION_UNSUPPORTED` | 安装 Python 3.11+（`brew install python`）后执行 `restart` |
| Mac 结果带 `OUTLOOK_STARTED` / `OUTLOOK_NOT_RUNNING` | Outlook 之前没开，最新邮件可能还没同步；等几分钟再查，或打开 Outlook |
| Windows COM 不可用 | 检查经典 Outlook 和服务的登录会话，或使用已配置的本地 OST/PST |
| `PORT_IN_USE` | 端口被其他程序占用；不用关那个程序，设置 `OUTLOOK_LOCAL_PORT` 和单独的 `OUTLOOK_LOCAL_STATE_DIR` 后重新启动，再运行 `mcp-config` 更新 Agent 配置 |
| Agent 连接失败 | 确认服务已启动，配置中的绝对路径和状态目录一致 |

## 开发与详细文档

```sh
npm ci --ignore-scripts
npm test
# macOS / Linux：合成缓存测试，不访问真实邮箱
python3 -m unittest discover -s macos -p 'test*.py'
```

- [macOS 配置、目录范围与原生 Python MCP](docs/macos.md)
- [Windows 安装参数、后端、分页协议与 HTTP API](docs/usage-reference.md)
- [Windows 正文搜索 COM 优化、正确性验证与三版本性能对比](docs/windows-fulltext-performance.md)
- [ost-mcp](https://github.com/3rg0n/ost-mcp)：Windows OST/PST 后端使用的解析器，固定版本和限制见详细参考。
