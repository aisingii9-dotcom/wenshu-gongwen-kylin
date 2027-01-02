#!/bin/bash
# 文枢公文排版助手 — WPS Mac 安装
set -e
BASE="$(cd "$(dirname "$0")" && pwd)"
# 仓库布局脚本在 mac/ 下、addon 在上一级；DMG 布局两者同级。自动识别。
if [ -d "$BASE/../addon" ]; then SRC="$BASE/../addon"; else SRC="$BASE/addon"; fi
NAME="WenShu"; VERSION="1.0.9"
# 沙盒版（官网/App Store 常见）与非沙盒版都装一份
for D in "$HOME/Library/Containers/com.kingsoft.wpsoffice.mac/Data/.kingsoft/wps/jsaddons" \
         "$HOME/Library/Containers/com.kingsoft.wpsoffice.mac.global/Data/.kingsoft/wps/jsaddons" \
         "$HOME/Library/Application Support/Kingsoft/wps/jsaddons"; do
  mkdir -p "$D"
  rm -rf "$D"/${NAME}_*/  # 清理旧版本目录，升版不留残留
  mkdir -p "$D/${NAME}_${VERSION}"
  for f in index.html ribbon.xml main.js gw-core.js pane.html pane.js pwd.html; do
    cp "$SRC/$f" "$D/${NAME}_${VERSION}/$f"
  done
  if [ -f "$D/publish.xml" ] && grep -q "name=\"$NAME\"" "$D/publish.xml"; then
    # 已有条目：更新 version 到当前版，其余加载项不动
    python3 - "$D/publish.xml" "$NAME" "$VERSION" <<'PYEOF'
import sys,re
p,name,ver=sys.argv[1],sys.argv[2],sys.argv[3]
s=open(p).read()
s=re.sub(r'(<jsplugin name="'+name+r'"[^>]*version=")[^"]*(")',r'\g<1>'+ver+r'\g<2>',s)
open(p,'w').write(s)
PYEOF
  elif [ -f "$D/publish.xml" ]; then
    cp "$D/publish.xml" "$D/publish.xml.bak"
    # 在 </jsplugins> 前插入本加载项，保留已有加载项
    python3 - "$D/publish.xml" "$NAME" "$VERSION" <<'PY'
import sys
p,name,ver=sys.argv[1],sys.argv[2],sys.argv[3]
s=open(p).read()
line=f'<jsplugin name="{name}" enable="enable_dev" url="file://" type="wps" version="{ver}" debug=""/>'
open(p,'w').write(s.replace('</jsplugins>',line+'\n</jsplugins>'))
PY
  elif [ ! -f "$D/publish.xml" ]; then
    cat > "$D/publish.xml" <<XML
<?xml version="1.0" encoding="UTF-8"?>
<jsplugins>
<jsplugin name="$NAME" enable="enable_dev" url="file://" type="wps" version="$VERSION" debug=""/>
</jsplugins>
XML
  fi
  echo "已装入：$D"
done
echo
echo "安装完成。请完全退出 WPS（⌘Q）后重新打开，新建/打开文字文档，功能区会出现「公文」选项卡。"
