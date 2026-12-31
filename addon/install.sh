#!/bin/bash
# 安装「文枢公文排版助手」WPS 加载项
set -e

SRC="$(cd "$(dirname "$0")" && pwd)"
NAME="WenShu"
VERSION="1.0.6"
D="$HOME/.local/share/Kingsoft/wps/jsaddons"
DIR="$D/${NAME}_${VERSION}"

echo "源目录：$SRC"
echo "目标：  $DIR"

# 关闭 WPS，避免加载项被占用（按进程名精确检测，避免误判当前 shell）
if ps -eo comm | grep -q -x -E "wps|et|wpp"; then
  echo "检测到 WPS 正在运行，请先关闭 WPS 再执行安装。"
  echo "（若已关闭仍提示，可执行：pkill -x wps）"
  exit 1
fi

mkdir -p "$D"
rm -rf "$D"/${NAME}_*/  # 清理旧版本目录，升版不留残留
mkdir -p "$DIR"

for f in index.html ribbon.xml main.js gw-core.js pane.html pane.js pwd.html; do
  if [ ! -f "$SRC/$f" ]; then
    echo "缺少文件：$f"
    exit 1
  fi
  cp "$SRC/$f" "$DIR/$f"
done

# 合并 publish.xml：移除旧的同名条目，保留其它插件
LINE="<jsplugin name=\"$NAME\" enable=\"enable_dev\" url=\"file://\" type=\"wps\" version=\"$VERSION\" debug=\"\"/>"
PUB="$D/publish.xml"
if [ -f "$PUB" ]; then
  awk -v n="$NAME" 'index($0, "name=\"" n "\"") == 0' "$PUB" > "$PUB.new"
else
  printf '<?xml version="1.0" encoding="UTF-8"?>\n<jsplugins>\n</jsplugins>\n' > "$PUB.new"
fi
awk -v l="$LINE" '{ if ($0 ~ /<\/jsplugins>/) print l; print }' "$PUB.new" > "$PUB"
rm -f "$PUB.new"

chmod -R a+rw "$D" 2>/dev/null || true

# 精准清除本加载项在 WPS 授权记录中的旧条目（含误点「否」留下的 enable=false），
# 保留其它插件的启用状态，避免整文件删除误伤
AUTH="$D/authaddin.json"
if [ -f "$AUTH" ]; then
  if command -v python3 >/dev/null 2>&1; then
    python3 - "$AUTH" "$NAME" <<'PY' || mv "$AUTH" "$AUTH.bak"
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
    raise
PY
  else
    mv "$AUTH" "$AUTH.bak"
  fi
fi

# 清理 WPS 加载项缓存，确保新版生效
for c in "$HOME"/.local/share/Kingsoft/wps/addons/data/*/cef/1/jsapi/cache; do
  [ -d "$c" ] && rm -rf "$c" 2>/dev/null || true
done
rm -f "$D/jsaddinblockhost.ini" 2>/dev/null || true

echo
echo "================================================================"
echo " 安装完成！请务必看这条提示："
echo " 首次启动 WPS 文字时，会弹出「是否启用加载项」提示，"
echo " 请点击「是 / 允许」，否则「公文」选项卡不会出现。"
echo " （若已误点「否」，执行 bash addon/fix.sh 即可一键修复）"
echo "================================================================"
echo "卸载：bash $(dirname "$0")/uninstall.sh"
