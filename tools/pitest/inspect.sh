#!/bin/sh
# 查看 pi 做出来的文档：读结构、渲染页面到 artifacts/pi/<名字>/check/，然后不保存关闭（--keep 则留着）。
# 用法：inspect.sh <名字> <文档名> [页码范围] [--keep]
name="$1"; doc="$2"; pages="${3:-all}"; keep="$4"
out="/e/wordcom/artifacts/pi/$name/check"
mkdir -p "$out"; rm -f "$out"/*.png
script="$out/script.txt"
python -c "
import json, sys
doc, pages, keep = sys.argv[1], sys.argv[2], sys.argv[3]
calls = [('get_outline', {'document': doc}), ('read_document', {'document': doc}), ('render_pages', {'document': doc, 'pages': pages, 'scale': 0.9})]
if keep != '--keep':
    calls.append(('close_document', {'document': doc, 'discard': True}))
open(sys.argv[4], 'w', encoding='utf-8').write('\n\n'.join(t + '\n' + json.dumps(a, ensure_ascii=False) for t, a in calls) + '\n')
" "$doc" "$pages" "$keep" "$script"
cd /e/wordcom && dotnet run --no-build --project tools/McpCall -- 'E:\wordcom\publish-test\WordMcp.exe' "$script" "$out" 2>&1 | grep -v '^--- \|^$'
