#!/bin/bash
# 「文枢公文排版助手」启用状态自检与一键修复
# 适用：误点 WPS「是否启用加载项」的「否」后，功能区「公文」选项卡消失
set -e

NAME="WenShu"
D="$HOME/.local/share/Kingsoft/wps/jsaddons"
AUTH="$D/authaddin.json"
CACHE_GLOB="$HOME/.local/share/Kingsoft/wps/addons/data/"*/cef/1/jsapi/cache

echo "================================================"
echo " 文枢公文排版助手 · 启用状态自检与修复"
echo "================================================"
echo "加载项目录：$D"
echo ""

# 1) 检查加载项文件是否就位
if [ ! -f "$D/publish.xml" ] || ! grep -q "name=\"$NAME\"" "$D/publish.xml"; then
  echo "[提示] publish.xml 中未找到 $NAME 注册项，看起来尚未安装。"
  echo "       请先执行：bash install.sh"
  exit 1
fi
echo "[OK] publish.xml 已注册 $NAME"

# 2) 检查 authaddin.json 里的启用状态
if [ ! -f "$AUTH" ]; then
  echo "[提示] 尚无 $AUTH（WPS 尚未生成启用记录）。"
  echo "       请启动 WPS 文字，当弹出「是否启用加载项」时务必点「是 / 允许」。"
  exit 0
fi

if command -v python3 >/dev/null 2>&1; then
  RESULT=$(python3 - "$AUTH" "$NAME" <<'PY'
import json, sys
path, name = sys.argv[1], sys.argv[2]
try:
    with open(path, encoding='utf-8') as f:
        data = json.load(f)
except Exception as e:
    print("PARSE_ERROR", e)
    sys.exit(0)

wps = data.get('wps', {})
found = False
changed = False
for key, val in list(wps.items()):
    if not isinstance(val, dict) or key == 'namelist':
        continue
    if val.get('name') == name:
        found = True
        if val.get('enable') is False:
            val['enable'] = True
            changed = True
        else:
            print("ALREADY_ENABLED")
            sys.exit(0)
if not found:
    print("NOT_FOUND")
elif changed:
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=4)
        f.write('\n')
    print("FIXED")
else:
    print("ALREADY_ENABLED")
PY
)
  case "$RESULT" in
    FIXED)
      echo "[已修复] authaddin.json 中 $NAME 的 enable 已由 false 改为 true"
      ;;
    ALREADY_ENABLED)
      echo "[OK] authaddin.json 中 $NAME 已处于启用状态"
      ;;
    NOT_FOUND)
      echo "[提示] authaddin.json 中尚无 $NAME 记录。"
      echo "       完全退出 WPS 后重新启动，弹窗时点「是 / 允许」即可。"
      ;;
    PARSE_ERROR*)
      echo "[警告] authaddin.json 解析失败：$RESULT"
      echo "       备份后将重建：mv \"$AUTH\" \"$AUTH.bak\""
      mv "$AUTH" "$AUTH.bak"
      echo "       重启 WPS 并在弹窗时点「是 / 允许」。"
      ;;
  esac
else
  echo "[警告] 未找到 python3，无法精确修改 $AUTH。"
  echo "       请手动用文本编辑器打开该文件，把 $NAME 对应的 \"enable\": false 改为 true。"
fi

# 3) 清缓存
for c in $CACHE_GLOB; do
  [ -d "$c" ] && rm -rf "$c" 2>/dev/null || true
done

echo ""
echo "------------------------------------------------"
echo "最后一步（关键）：请完全退出 WPS（含后台进程/托盘），"
echo "再重新启动 WPS 文字，功能区右侧应出现「公文」选项卡。"
echo "若仍弹出「是否启用加载项」，请点「是 / 允许」。"
echo "------------------------------------------------"
