#!/bin/zsh
cd -- "${0:A:h}" || exit 1
if ! command -v node >/dev/null 2>&1; then
  echo '请先安装 Node.js 22 或更新版本，再启动工作台。'
  read -r '?按回车键退出'
  exit 1
fi
if [[ ! -d node_modules/@coze/api ]]; then
  echo '首次运行请先在本目录执行 npm install，安装扣子官方 SDK。'
  read -r '?按回车键退出'
  exit 1
fi
node --env-file-if-exists=.env.local server.mjs
read -r '?工作台已停止。按回车键关闭窗口'
