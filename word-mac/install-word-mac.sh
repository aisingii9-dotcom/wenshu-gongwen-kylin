#!/bin/bash
# 文枢公文排版助手 — Mac Word 版安装
# 把构建好的 WenShuGW.dotm 装入 Word 启动模板目录；已有旧版先备份
set -e
SRC="$(cd "$(dirname "$0")" && pwd)"
DOTM="$SRC/WenShuGW.dotm"
STARTUPS=("$HOME/Library/Group Containers/UBF8T346G9.Office/User Content.localized/Startup.localized/Word"
          "$HOME/Library/Group Containers/UBF8T346G9.Office/User Content/Startup/Word")

if [ ! -f "$DOTM" ]; then
  echo "缺少 WenShuGW.dotm，请先按 README「构建」一节生成。"
  exit 1
fi
if pgrep -x "Microsoft Word" >/dev/null; then
  echo "检测到 Word 正在运行，请先完全退出 Word（⌘Q）再安装。"
  exit 1
fi
TS="$(date +%Y%m%d-%H%M%S)"
for STARTUP in "${STARTUPS[@]}"; do
  mkdir -p "$STARTUP"
  # 备份同名旧模板与基础版公文排版模板（不删除，只改名留底）
  for old in "$STARTUP/WenShuGW.dotm" "$STARTUP/公文排版-Mac版.dotm"; do
    if [ -f "$old" ]; then
      mv "$old" "$old.bak-$TS"
      echo "已备份：$old -> $old.bak-$TS"
    fi
  done
  cp "$DOTM" "$STARTUP/WenShuGW.dotm"
  echo "安装完成：$STARTUP/WenShuGW.dotm"
done
echo "打开 Word，功能区应出现「公文」选项卡。首次打开若提示启用宏，请选择启用。"
echo "卸载：删除该文件，并把 .bak 备份改回原名即可恢复旧版。"

# 原生对话框（排版设置/发文机关/密码/图片导出）：编译 Swift 源码到 Application Support
# Word Mac VBA 不支持 UserForm，对话框由 WenShuDialog 程序提供，VBA 经 MacScript 调用
DIALOG_SRC="$SRC/dialog/WenShuDialog.swift"
DIALOG_DIR="$HOME/Library/Application Support/WenShuGW"
if [ -f "$DIALOG_SRC" ]; then
  if command -v swiftc >/dev/null 2>&1; then
    mkdir -p "$DIALOG_DIR"
    if swiftc -O -o "$DIALOG_DIR/WenShuDialog" "$DIALOG_SRC" 2>/dev/null; then
      echo "对话框程序已安装：$DIALOG_DIR/WenShuDialog"
    else
      echo "警告：对话框程序编译失败，排版设置将回退 InputBox 输入。"
    fi
  else
    echo "警告：未找到 swiftc（需 Xcode 命令行工具），排版设置将回退 InputBox 输入。"
  fi
fi

# AppleScriptTask 桥：Word 沙盒内 MacScript 无法 do shell script，
# 对话框调用必须经 ~/Library/Application Scripts/com.microsoft.Word/ 下的脚本
BRIDGE_SRC="$SRC/dialog/WenShuGW.applescript"
BRIDGE_DIR="$HOME/Library/Application Scripts/com.microsoft.Word"
if [ -f "$BRIDGE_SRC" ]; then
  mkdir -p "$BRIDGE_DIR"
  cp "$BRIDGE_SRC" "$BRIDGE_DIR/WenShuGW.applescript"
  echo "对话框桥已安装：$BRIDGE_DIR/WenShuGW.applescript"
fi
