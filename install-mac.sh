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

# Files this installer needs; an older checkout lacks some of them.
needs="src/mac-python.mjs scripts/check-mcp.mjs macos/outlook_app.py"
current() { for file in $needs; do [ -f "$1/$file" ] || return 1; done; }

# Only `sh path/to/install-mac.sh` inside a checkout uses that checkout. Under `curl … | sh`,
# $0 is the shell, and a downloaded copy sits outside any checkout; both install normally.
here=
case $0 in
  *install-mac.sh)
    if [ -f "$0" ]; then
      dir=$(CDPATH= cd -- "$(dirname -- "$0")" && pwd)
      [ -f "$dir/bin/outlook.mjs" ] && here=$dir
    fi ;;
esac
if [ -n "$here" ]; then
  project=$here
else
  project=${OUTLOOK_CLI_DIR:-"$HOME/outlook-cli"}
  command -v git >/dev/null 2>&1 || stop "没有找到 git。运行 xcode-select --install 安装后重试。"
  if [ -f "$project/bin/outlook.mjs" ]; then
    if [ -n "$(git -C "$project" status --porcelain --untracked-files=no 2>/dev/null || echo unknown)" ]; then
      say "$project 有本地改动，保留原样，不更新代码。"
    elif [ "$(git -C "$project" rev-parse --abbrev-ref HEAD 2>/dev/null)" != main ]; then
      say "$project 不在 main 分支，保留原样，不更新代码。"
    else
      say "更新 $project 到最新版本"
      git -C "$project" pull --quiet --ff-only \
        || stop "无法自动更新 $project（可能有本地提交）。处理后重试，或设置 OUTLOOK_CLI_DIR 换一个新目录。"
    fi
    current "$project" || stop "$project 里是旧版本，缺少安装需要的文件，上面说明了为什么没有更新。提交或备份本地改动后运行 git -C \"$project\" pull，或设置 OUTLOOK_CLI_DIR 换一个新目录后重新运行。"
  else
    [ -e "$project" ] && stop "$project 已存在但不是 Outlook CLI，请设置 OUTLOOK_CLI_DIR 换一个目录。"
    say "下载 Outlook CLI 到 $project"
    git clone --quiet --branch main --single-branch "$REPO" "$project"
  fi
fi
current "$project" || stop "$project 缺少安装需要的文件，请重新下载 Outlook CLI。"
cd "$project"
say "安装目录：$project"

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
if ! started=$(node bin/outlook.mjs restart 2>&1 >/dev/null); then
  printf '%s\n' "$started" >&2
  case $started in
    *PORT_IN_USE*)
      port=${OUTLOOK_LOCAL_PORT:-17379}
      next=$((port + 10))
      settings="OUTLOOK_LOCAL_PORT=$next OUTLOOK_LOCAL_STATE_DIR=\"\$HOME/Library/Caches/outlook-cli/service-$next\""
      if [ -n "$here" ]; then again="$settings sh \"$project/install-mac.sh\""
      else again="curl -fsSL https://raw.githubusercontent.com/guanglinhuang99/outlook-cli/main/install-mac.sh | $settings sh"; fi
      stop "端口 $port 已被其他程序占用，服务没能启动。那个程序不用关，换一个空闲端口重新运行安装，例如：
  $again
生成的 Agent 配置会自动带上新端口。" ;;
    *) stop "服务没能启动，原因见上面的信息。处理后重新运行本脚本。" ;;
  esac
fi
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
