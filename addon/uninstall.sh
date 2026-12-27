#!/bin/bash
# 卸载「文枢公文排版助手」WPS 加载项
NAME="WenShu"
VERSION="1.0.1"
D="$HOME/.local/share/Kingsoft/wps/jsaddons"
DIR="$D/${NAME}_${VERSION}"

if ps -eo comm | grep -q -x -E "wps|et|wpp"; then
  echo "检测到 WPS 正在运行，请先关闭 WPS 再卸载。"
  exit 1
fi

rm -rf "$D"/${NAME}_*/  # 所有版本目录一并清
rm -f "$D/publish.xml" "$D/authaddin.json" "$D/jsaddinblockhost.ini"
rm -rf "$HOME/.local/share/Kingsoft/wps/addons/data/linux-aarch64/cef/1/jsapi/cache" 2>/dev/null || true

echo "已卸载。WPS 功能区中的「公文」选项卡将消失。"
