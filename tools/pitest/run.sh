#!/bin/sh
# 让 pi 按 artifacts/pi/<名字>/prompt.txt 做一次 Word 任务；attach.txt 里每行一个要附带的文件（图片等）。
# 在该目录里运行 pi，会话和 pi 自己写出的文件都落在那里；结束时 pi.log 末尾写 exit=<退出码>。
# 测试用 publish-test 里的服务：项目级 .pi/mcp.json 按名字覆盖全局的 wordmcp，不动用户正在用的 publish\WordMcp.exe。
name="$1"
dir="/e/wordcom/artifacts/pi/$name"
cd "$dir" || exit 2
rm -f pi.log
mkdir -p .pi
cp /e/wordcom/tools/pitest/mcp.json .pi/mcp.json
date +%s > started
set --
if [ -f attach.txt ]; then
  while IFS= read -r file; do
    [ -n "$file" ] && set -- "$@" "@$file"
  done < attach.txt
fi
pi -p "$@" "$(cat prompt.txt)" > pi.log 2>&1
echo "exit=$?" >> pi.log
