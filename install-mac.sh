#!/bin/sh
# One-step macOS install: checks Node.js, Python and Outlook, installs dependencies,
# starts the read-only service, verifies the mailbox and writes the MCP configuration.
# Run from a clone:  sh install-mac.sh
# Or without a clone: curl -fsSL https://raw.githubusercontent.com/guanglinhuang99/outlook-cli/main/install-mac.sh | sh
set -eu

REPO=https://github.com/guanglinhuang99/outlook-cli.git
NODE_MAJOR=22

say() { printf '%s\n' "$*"; }
stop() { printf '\n安装未完成：%s\n' "$*" >&2; exit 1; }

[ "$(uname -s)" = Darwin ] || stop "这个脚本只用于 macOS。Windows 请使用安装包 install.cmd。"

here=$(CDPATH= cd -- "$(dirname -- "$0")" 2>/dev/null && pwd || true)
if [ -n "$here" ] && [ -f "$here/bin/outlook.mjs" ] && [ -f "$here/macos/common_worker.py" ]; then
  project=$here
else
  project=${OUTLOOK_CLI_DIR:-"$HOME/outlook-cli"}
  if [ -f "$project/bin/outlook.mjs" ]; then
    say "使用已有目录 $project"
  else
    command -v git >/dev/null 2>&1 || stop "没有找到 git。运行 xcode-select --install 安装后重试。"
    [ -e "$project" ] && stop "$project 已存在但不是 Outlook CLI，请设置 OUTLOOK_CLI_DIR 换一个目录。"
    say "下载 Outlook CLI 到 $project"
    git clone --quiet --branch main --single-branch "$REPO" "$project"
  fi
fi
cd "$project"

say "1/5 检查 Node.js"
command -v node >/dev/null 2>&1 || stop "没有找到 Node.js。从 https://nodejs.org 安装 $NODE_MAJOR 或更新版本（或 brew install node）后重试。"
major=$(node -p 'process.versions.node.split(".")[0]')
[ "$major" -ge "$NODE_MAJOR" ] || stop "Node.js 版本是 $(node -v)，需要 $NODE_MAJOR 或更新版本。升级后重试。"
command -v npm >/dev/null 2>&1 || stop "没有找到 npm，请重新安装 Node.js。"

say "2/5 检查 Python 3.11+"
python=$(node --input-type=module -e "import { macPython } from './src/mac-python.mjs'; console.log(macPython())")
"$python" -I -c 'import sys; raise SystemExit(sys.version_info < (3, 11))' 2>/dev/null \
  || stop "没有找到 Python 3.11 或更新版本（macOS 自带的是 3.9）。运行 brew install python，或从 https://www.python.org 安装后重试。"
say "   使用 $("$python" -I -c 'import sys; print(sys.executable)')"

say "3/5 检查 Outlook"
if [ ! -d "/Applications/Microsoft Outlook.app" ] && [ ! -d "$HOME/Applications/Microsoft Outlook.app" ]; then
  stop "没有找到 Microsoft Outlook。先安装 Outlook 并登录邮箱、等邮件同步后重试。"
fi

say "4/5 安装依赖"
npm ci --ignore-scripts --no-audit --no-fund --no-update-notifier --loglevel=error

say "5/5 启动服务并检查邮箱（首次建立索引可能需要几分钟）"
node bin/outlook.mjs restart >/dev/null
if ! health=$(node bin/outlook.mjs health 2>&1); then
  printf '%s\n' "$health" >&2
  case $health in
    *"exactly one HxStore profile"*) stop "这台 Mac 上有多个 Outlook 账户资料。设置 OUTLOOK_MAC_PROFILE 为要读取的资料目录后重新运行本脚本。" ;;
    *) stop "服务已安装，但读取邮箱失败，原因见上面的信息。处理后重新运行本脚本。" ;;
  esac
fi

node bin/outlook.mjs mcp-config > mcp-config.local.json
node scripts/check-mcp.mjs mcp-config.local.json --health >/dev/null \
  || stop "MCP 接入检查失败。运行 node scripts/check-mcp.mjs mcp-config.local.json --health 查看原因。"

say ""
say "安装完成，邮箱可以读取。"
say "命令行：sh $project/outlook.sh today --folder inbox"
say "Agent 接入：把 $project/mcp-config.local.json 里的 outlook-local 加到 Agent 的 MCP 设置。"
say "Outlook 没开时，查询会在后台自动打开它。"
