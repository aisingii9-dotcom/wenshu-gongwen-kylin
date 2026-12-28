#!/bin/bash
# 卸载「文枢公文排版助手」WPS 加载项
NAME="WenShu"
VERSION="1.0.4"
D="$HOME/.local/share/Kingsoft/wps/jsaddons"
DIR="$D/${NAME}_${VERSION}"

if ps -eo comm | grep -q -x -E "wps|et|wpp"; then
  echo "检测到 WPS 正在运行，请先关闭 WPS 再卸载。"
  exit 1
fi

rm -rf "$D"/${NAME}_*/  # 清除所有版本目录
# 仅移除本加载项在 publish.xml 中的注册行，保留其它插件
if [ -f "$D/publish.xml" ]; then
  awk -v n="$NAME" 'index($0, "name=\"" n "\"") == 0' "$D/publish.xml" > "$D/publish.xml.new"
  mv "$D/publish.xml.new" "$D/publish.xml"
fi
# 精准清除本加载项的启用记录，保留其它插件
AUTH="$D/authaddin.json"
if [ -f "$AUTH" ] && command -v python3 >/dev/null 2>&1; then
  python3 - "$AUTH" "$NAME" <<'PY' || true
import json, sys
p, name = sys.argv[1], sys.argv[2]
try:
    with open(p, encoding='utf-8') as f:
        data = json.load(f)
    wps = data.get('wps', {})
    keys = [k for k, v in wps.items()
            if isinstance(v, dict) and v.get('name') == name]
    for k in keys:
        del wps[k]
    if 'namelist' in wps and keys:
        parts = [x for x in str(wps['namelist']).split(';')
                 if x and x not in keys]
        wps['namelist'] = ';'.join(parts)
    with open(p, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=4)
        f.write('\n')
except Exception:
    pass
PY
fi
for c in "$HOME"/.local/share/Kingsoft/wps/addons/data/*/cef/1/jsapi/cache; do
  [ -d "$c" ] && rm -rf "$c" 2>/dev/null || true
done

echo "已卸载。WPS 功能区中的「公文」选项卡将消失。"
