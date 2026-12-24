# 文枢公文排版助手 — WPS Mac 版

与麒麟版同一套 JS 加载项代码（`../addon/`），Mac 上只需把加载项装入 WPS 的 jsaddons 目录。

## 安装

1. 安装 WPS Office for Mac（官网或 App Store）
2. 克隆/下载本仓库后，在终端运行：

```bash
bash mac/install-mac.sh
```

脚本会把加载项装入三个可能位置（沙盒版、国际版、非沙盒版），已有其他加载项时合并保留。
3. 完全退出 WPS（⌘Q）后重新打开，新建/打开文字文档，功能区出现「公文」选项卡。

## 卸载

```bash
bash mac/uninstall-mac.sh
```

完全退出 WPS 后重开生效。

> 已在 Mac mini（Apple Silicon）+ WPS Mac 实测：选项卡正常加载，一键排版可用。
