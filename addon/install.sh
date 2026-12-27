#!/bin/bash
# 安装「文枢公文排版助手」WPS 加载项
set -e

SRC="$(cd "$(dirname "$0")" && pwd)"
NAME="WenShu"
VERSION="1.0.1"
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
rm -rf "$DIR"
mkdir -p "$DIR"

for f in index.html ribbon.xml main.js gw-core.js pane.html pane.js; do
  if [ ! -f "$SRC/$f" ]; then
    echo "缺少文件：$f"
    exit 1
  fi
  cp "$SRC/$f" "$DIR/$f"
done

cat > "$D/publish.xml" <<EOF
<?xml version="1.0" encoding="UTF-8"?>
<jsplugins>
<jsplugin name="$NAME" enable="enable_dev" url="file://" type="wps" version="$VERSION" debug=""/>
</jsplugins>
EOF

chmod -R a+rw "$D" 2>/dev/null || true

# 清理 WPS 加载项缓存，确保新版生效
rm -rf "$HOME/.local/share/Kingsoft/wps/addons/data/linux-aarch64/cef/1/jsapi/cache" 2>/dev/null || true
rm -f "$D/authaddin.json" "$D/jsaddinblockhost.ini" 2>/dev/null || true

echo
echo "安装完成。"
echo "请启动 WPS 文字，打开任意文档，功能区会出现「公文」选项卡。"
echo "卸载：bash $(dirname "$0")/uninstall.sh"
