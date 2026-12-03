# Windows 邮件服务的 Tailscale 内网接入

本文写给要安装、启用或接入这项功能的 Agent。打开后，同一 Tailscale 网络里的其他机器可以通过 MCP 读这台 Windows 电脑的 Outlook 邮件。功能默认关闭。

## 它做什么，不做什么

- 服务另开一个端口，只在本机的 Tailscale IPv4 地址（100.64.0.0/10 段，例如 `100.91.69.46`）上监听，只提供 `/mcp`。可用工具与本机 MCP 相同，Windows 上共 13 个，全部只读。
- 不监听 `0.0.0.0`、局域网地址或公网地址，局域网和公网都连不上。
- 以下请求一律返回 403，错误码为 `REMOTE_FORBIDDEN`：没带口令、口令错误、带 `Origin` 请求头（浏览器发起的请求），或者来源地址不在 Tailscale 网段。访问 `/mcp` 以外的路径返回 404。命令行用的 `/rpc` 和服务状态 `/status` 仍只在本机 `127.0.0.1` 上提供。
- 远程访问用单独的口令，和本机服务的令牌分开。口令存在安装目录的 `.runtime\service\remote-token.json`，重启服务、重新安装后都不变。
- 拿到口令的机器就能读这台电脑的邮件，只把它交给信任的机器。

## 前提

- 邮件电脑：64 位 Windows，装有经典 Outlook，已经可以用 [Windows 安装说明](../INSTALL-WINDOWS.md) 正常安装本服务。不需要管理员权限。
- 邮件电脑和接入的机器都已登录同一个 Tailscale 网络，在 Tailscale 管理后台的访问控制里，两台机器之间允许连接。
- 接入的机器上有支持 Streamable HTTP 的 MCP 客户端。

## 一、在邮件电脑上安装并打开

在解压后的安装包目录里运行。`-RemotePort` 是远程端口，可以自选，范围 1024 到 65535，不能与本机端口 `-Port`（默认 17379）相同：

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\install.ps1 -RemotePort 17380
```

需要开机登录后自动启动时，加上 `-AutoStart`：

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\install.ps1 -RemotePort 17380 -AutoStart
```

- **已经装过**：在同一个安装包目录里，用相同的 `-InstallDir`（默认 `%LOCALAPPDATA%\OutlookLocal`）加 `-RemotePort` 重新运行安装器即可。安装器会先停止原来的服务，装完再启动。本机端口沿用原来的设置。
- **端口被占用**：安装器会停下并提示换一个 `-RemotePort`。
- **安装成功的标志**：输出里有 `Remote MCP:        port 17380, Tailscale network only`。
- **之后重装**：不写 `-RemotePort` 时沿用上次的设置；写 `-RemotePort 0` 就关闭远程接入。

## 二、确认已经打开

在邮件电脑的安装目录里运行：

```powershell
.\outlook.cmd status
```

返回结果里的 `remote` 字段应该是：

```json
{ "enabled": true, "port": 17380, "address": "100.x.x.x", "listening": true, "error": null }
```

可选：确认只在 Tailscale 地址上监听。结果里应该只有一行，本地地址是 `100.` 开头：

```powershell
Get-NetTCPConnection -State Listen -LocalPort 17380 | Select-Object LocalAddress, LocalPort
```

如果 `listening` 是 `false`，看 `error` 字段：

| `error` | 含义 | 处理 |
|---|---|---|
| `TAILSCALE_NOT_CONNECTED` | 这台电脑没有连上 Tailscale | 登录或连接 Tailscale。服务每 30 秒重试一次，连上后自动开始监听，不用重启服务 |
| `REMOTE_PORT_IN_USE` | 远程端口被其他程序占用 | 换一个端口，用 `-RemotePort` 重新运行安装器 |
| `REMOTE_LISTEN_FAILED` | 其他监听错误 | 运行 `.\outlook.cmd restart`；还不行就换一个端口重装 |

`remote` 为 `{ "enabled": false }` 表示远程接入没有打开，按第一节的命令重新安装。

## 三、拿到接入配置

在邮件电脑上运行：

```powershell
.\outlook.cmd remote-config
```

输出是标准的 `mcpServers` 配置：

```json
{
  "mcpServers": {
    "outlook-remote": {
      "type": "http",
      "url": "http://100.x.x.x:17380/mcp",
      "headers": { "Authorization": "Bearer <口令>" }
    }
  }
}
```

把这段输出原样交给接入机器的 Agent。不要把它提交到代码仓库，也不要贴到公开的地方。

| 报错 | 处理 |
|---|---|
| `REMOTE_DISABLED` | 远程接入没有打开，按第一节重新安装 |
| `REMOTE_UNAVAILABLE` | 还没有开始监听，先按第二节排查 |
| `SERVICE_NOT_RUNNING` | 服务没有运行，先执行 `.\outlook.cmd start` |

## 四、在另一台机器上接入

客户端支持导入 `mcpServers` JSON 时，直接合并上面的 `outlook-remote` 条目，保留原有的其他服务器。

Claude Code：

```bash
claude mcp add --transport http outlook-remote "http://100.x.x.x:17380/mcp" --header "Authorization: Bearer <口令>"
```

其他客户端在它的 MCP 设置里按下面三项填写，不同客户端的字段名会不一样：

- 传输方式：HTTP（Streamable HTTP）
- 地址：配置里的 `url`
- 请求头：`Authorization: Bearer <口令>`

接入后，先让 Agent 调用 `outlook_health` 检查。返回 `connected: true` 就说明已经接通。

不经过客户端、直接测试连通性。从接入机器上执行，不带口令时应该返回 `403`：

```bash
curl -s -o /dev/null -w "%{http_code}\n" -X POST http://100.x.x.x:17380/mcp
```

| 现象 | 原因和处理 |
|---|---|
| 连接超时 | 两台机器不在同一个 Tailscale 网络，或 Tailscale 访问控制不允许连接。在接入机器上执行 `tailscale ping 100.x.x.x` 检查 |
| 403 `REMOTE_FORBIDDEN` | 口令不对、带了 `Origin` 请求头，或接入机器不是从 Tailscale 地址连过来的。重新取一次 `remote-config` |
| 404 | 地址要以 `/mcp` 结尾 |
| 工具返回 `OUTLOOK_UNAVAILABLE` 等邮箱错误 | 连接本身没问题，是邮件电脑上的 Outlook 出了问题。在邮件电脑上运行 `.\outlook.cmd health` 查看 |

经 Tailscale 中转时，一次调用通常在 0.3 到 2 秒之间，全文搜索要几秒。

## 五、作废口令、关闭

**作废口令**：在邮件电脑上删除口令文件，再重启服务，旧口令立即失效。然后把新的 `remote-config` 发给仍然需要接入的机器：

```powershell
Remove-Item "$env:LOCALAPPDATA\OutlookLocal\.runtime\service\remote-token.json"
.\outlook.cmd restart
.\outlook.cmd remote-config
```

安装在其他目录时，把路径换成实际的安装目录。

**关闭远程接入**：

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\install.ps1 -RemotePort 0
```

macOS 不用这项功能。Mac 上的邮件服务通过 SSH 给其他机器使用，见 [Apple Mail 迁移说明](applemail-migration.md)。
