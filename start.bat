@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"

rem 优先用同目录自带的 node.exe；没有就退回 PATH 里的 node。
set "NODE_BIN=%~dp0node.exe"
if not exist "%NODE_BIN%" set "NODE_BIN=node"

echo 正在启动 docx-ai...
"%NODE_BIN%" "%~dp0server\index.mjs"

echo.
echo 服务已退出。窗口保留，按任意键关闭。
pause >nul
