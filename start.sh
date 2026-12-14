#!/usr/bin/env sh
# 优先用同目录自带的 node，没有就用 PATH 里的 node。
set -u
DIR=$(CDPATH= cd -- "$(dirname -- "$0")" && pwd -P)

if [ -x "$DIR/node" ]; then
  NODE_BIN="$DIR/node"
elif [ -x "$DIR/node.exe" ]; then
  NODE_BIN="$DIR/node.exe"
elif command -v node >/dev/null 2>&1; then
  NODE_BIN=node
else
  echo "找不到 node：请把 node 装进 PATH，或把 node 可执行文件放到本目录。" >&2
  exit 127
fi

echo "正在启动 docx-ai..."
"$NODE_BIN" "$DIR/server/index.mjs"
status=$?

echo
echo "服务已退出（$status）。"
if [ -t 0 ]; then
  printf '按回车关闭...'
  read -r _ || true
fi
exit "$status"
