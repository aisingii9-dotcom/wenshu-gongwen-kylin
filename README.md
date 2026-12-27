# 文枢公文排版助手

公文排版助手，覆盖银河麒麟 WPS、WPS for Mac 与 Microsoft Word for Mac。按《党政机关公文格式》（GB/T 9704—2012）一键完成公文排版。

![排版前后对比](screenshots/03-排版前后对比.png)

> 左：排版前　右：点击「一键排版」后

「文枢」取"文章枢纽"之意，面向银河麒麟 + WPS Linux，已适配 WPS for Mac，并移植了 Microsoft Word for Mac 版（VBA 全局模板，beta），基于开源项目
[小恐龙公文排版助手](https://github.com/xkonglong/gw)（Windows 上的 Word/WPS VSTO 加载项）改写为
**WPS JS 加载项**，直接操作 WPS 中当前打开的文档。

---

## 特性

- **一键排版** — 自动识别主标题、主送机关、各级标题、正文、附件说明、落款，完成版面、段落间距、页码
- **符合国标** — A4、页边距 37/35/28/26mm、每页 22 行每行 28 字、二号方正小标宋标题、三号仿宋正文
- **段落间距** — 标题与正文空 1 行、正文与落款空 2 行、有附件时附件前后按国标留白
- **固定行距** — 默认 30 磅，可在设置里改为「单倍（贴文档网格）」
- **公文部件** — 单行/联合发文机关标志、红色函线、装订线、版记线
- **页码** — 单页码居右空一字、双页码居左空一字（国标）
- **文字工具** — 断行重排、换行符转回车、删空行/空格/超链接、中英文加空格、标点中英互转
- **多种格式** — 支持 `.docx` / `.doc` / `.wps`，可导出 PDF 副本

## 运行环境

| 项目 | 要求 |
|---|---|
| 系统 | 银河麒麟桌面版 V10（Debian/Ubuntu 系，已实测 SP1），其他 Debian/Ubuntu 系 Linux 可用；macOS（Apple Silicon 已实测） |
| 软件 | WPS Office for Linux 12.x（已实测 12.8.2 / Build 12.1.2.25897）；WPS Office for Mac |
| 架构 | aarch64（arm64）/ x86_64 均可；`.deb` 为 `all` 架构通吃 |

无需联网，无需后台服务，不含任何恶意代码。

## 安装

### 方式一：DEB 包（推荐，架构无关）

银河麒麟桌面版 V10 基于 Debian/Ubuntu，用 `dpkg`/`apt`，可直接装 `.deb`：

```bash
sudo dpkg -i dist/wenshu-gongwen-kylin_1.0.0_all.deb
```

`_all.deb` 表示纯脚本、不分 CPU 架构，arm64（飞腾/鲲鹏）与 x86_64（兆芯/海光）通用。
卸载：`sudo dpkg -r wenshu-gongwen-kylin`。

> 服务器版 V10 是 RPM 系（yum/dnf），不适用 `.deb`，请用下面的脚本方式。

### 方式二：脚本安装

```bash
git clone https://github.com/aisingii9-dotcom/wenshu-gongwen-kylin.git
cd wenshu-gongwen-kylin/addon
bash install.sh          # 需先关闭 WPS
```

装完启动 WPS 文字，打开任意文档，功能区会出现 **「公文」** 选项卡。

卸载：

```bash
cd wenshu-gongwen-kylin/addon
bash uninstall.sh        # 需先关闭 WPS
```

安装位置：`~/.local/share/Kingsoft/wps/jsaddons/WenShu_1.0.0/`

### 方式三：WPS for Mac

```bash
git clone https://github.com/aisingii9-dotcom/wenshu-gongwen-kylin.git
cd wenshu-gongwen-kylin
bash mac/install-mac.sh
```

脚本把加载项装入 WPS Mac 的 jsaddons 目录（沙盒版/国际版/非沙盒版均覆盖，已有其他加载项时合并保留）。装完完全退出 WPS（⌘Q）再重开，文字文档功能区出现 **「公文」** 选项卡。卸载：`bash mac/uninstall-mac.sh`。详见 [mac/README.md](mac/README.md)。

### 方式四：Microsoft Word for Mac（beta）

```bash
git clone https://github.com/aisingii9-dotcom/wenshu-gongwen-kylin.git
cd wenshu-gongwen-kylin/word-mac
bash install-word-mac.sh   # 先完全退出 Word
```

VBA 全局模板版，功能区「公文」选项卡与 WPS 版一致（Fluent 线性图标、按工作流分组），
原生 Swift 对话框处理设置/发文机关/密码/图片导出。2026-12-27 在 Word 16.118.1 实测
一键排版可用（含段首空格清理）。宏安全需允许启用宏。构建与 customUI 避坑见
[word-mac/README.md](word-mac/README.md)，也可直接下 Release 里的
`wenshu-word-mac-beta.zip`。

## 使用

打开公文 → 点击「公文」选项卡 → **一键排版**。

![功能区](screenshots/01-功能区.png)

### 功能区

**版面** — 一键排版、页面设置 ｜ 中文缩进、删页眉线 ｜ 排版工具▾

**标题与正文** — 正文 ｜ 公文标题、一级标题 ｜ 二级标题、字体▾ ｜ 文字标记▾、编号转文字 ｜ 公文样式

**插入** — 插入日期、插入横页 ｜ 插入分页符、横线▾ ｜ 公文部件▾、页码▾、符号▾、公章

**其他** — 副本▾ ｜ 限制编辑、文档加密▾ ｜ 使用说明、关于插件

### 页面设置

点「页面设置」弹出模态对话框，可调整页边距、版心、行距、字号、字体、一键排版选项、公章路径。

![排版设置](screenshots/02-排版设置对话框.png)

### 公文部件

![公文部件](screenshots/05-公文部件版头.png)

---

## 排版参数

| 项目 | 默认值 |
|---|---|
| 纸张 | A4（210×297mm） |
| 页边距 | 上 37 / 下 35 / 左 28 / 右 26 mm |
| 页眉 / 页脚 | 15 / 24.7 mm |
| 版心 | 每页 22 行、每行 28 字 |
| 行距 | 固定值 30 磅 |
| 标题 | 方正小标宋简体 22 磅（二号） |
| 一级标题 / 二级标题 | 黑体 16 磅 / 楷体_GB2312 16 磅 |
| 正文 | 仿宋_GB2312 16 磅（三号） |
| 版记 / 页码 | 仿宋_GB2312 14 磅 / 宋体 14 磅（四号） |
| 西文 | Times New Roman |

字体名默认写的是本机已安装的家族名。文档要拿到 Windows 上打开时，可在「页面设置」里改回
「黑体」「仿宋_GB2312」「楷体_GB2312」「方正小标宋简体」等标准名。

> **注意**：WPS 字号只接受 0.5 磅步进。填 21.75 会被存成 21.5，请直接填 22 / 16 / 14。

## 目录结构

```
wenshu-gongwen-kylin/
├── addon/                软件本体（WPS 加载项）
│   ├── index.html        加载项入口
│   ├── ribbon.xml        功能区定义
│   ├── main.js           按钮回调
│   ├── gw-core.js        排版核心库
│   ├── pane.html         排版设置对话框
│   ├── pane.js           对话框逻辑
│   ├── install.sh        安装脚本
│   └── uninstall.sh      卸载脚本
├── mac/                  WPS for Mac 安装/卸载脚本
├── word-mac/             Microsoft Word for Mac 版（VBA 模板 beta）
│   ├── WenShuGW.dotm     已构建模板（可直接安装）
│   ├── src/              VBA 源码 + customUI + 图标
│   ├── dialog/           原生对话框（Swift/AppleScript）
│   └── install-word-mac.sh
├── dist/                 安装包（.deb / .dmg）
│   ├── wenshu-gongwen-kylin_1.0.0_all.deb
│   └── wenshu-gongwen-mac_1.0.0.dmg
├── docs/                 文档
├── examples/             示例文档（排版前 / 排版后）
├── screenshots/          截图
├── CHANGELOG.md          更新日志
├── LICENSE               MIT 协议
└── README.md
```

## 开发与验证

在 WPS 12.8.2 上实测：

- **一键排版** — 15 段测试公文 → 标题 1、层级标题 4、正文 7、附件说明 1、落款 2、合并断行 1，
  XML 逐项核对通过（字体、字号、缩进、对齐、页边距、22×28 网格、30 磅行距、页脚 PAGE 域）
- **格式互通** — `.docx` 排版 → 另存 `.wps` → 在 `.wps` 上再次排版 → 另存 `.doc` → 再存 `.wps`，
  全部成功，重新打开后排版完整保留
- **全功能自检** — 36 项零错误

### WPS 加载项开发要点

改完 `ribbon.xml` / `main.js` 后，需清除缓存才能生效：

```bash
rm -rf ~/.local/share/Kingsoft/wps/addons/data/linux-aarch64/cef/1/jsapi/cache
```

几点踩过的坑：

- 常量在 `wps.Enum` 下（6130 个），`wps.wdXxx` 直接访问是 `undefined`
- 字号只接受 0.5 磅步进；`Range.Text` 赋值会吞掉段落标记
- `wps.ShowDialog(url, 标题, 宽, 高, 模态)` 是 5 参数签名
- 功能区 `<buttonGroup>` 是横排打包，`<box boxStyle="vertical">` 才是垂直堆叠；
  相邻 box 之间要加 `<separator>`，否则 WPS 会合并成一列
- `<menu>` 不能带 `onAction`，否则下拉失效
- 大量 `imageMso` 在 WPS Linux 上无效（显示为问号）

## 已知限制

- 一键排版的标题识别是启发式规则，正式发文前请通读校对分页与落款
- 表格内文字不参与一键排版（可用选中范围的方式单独处理）
- 公章图片需先在「页面设置」里填完整路径（加载项内无法弹出系统文件对话框）
- 「生成 PNG/JPG 图片副本」WPS Linux 无整篇导出能力，会提示改用 WPS 菜单「文件 → 输出为图片」
- 未移植原项目的：朗读、版头 `.dotx` 模板
- Word for Mac 版为 beta：模板未签名，首次需在宏安全里允许启用宏；本机缺仿宋_GB2312/楷体_GB2312/方正小标宋简体时为替代显示，装字体后即正常

## 致谢

本项目基于 [小恐龙公文排版助手](https://github.com/xkonglong/gw)（小恐龙工作室，MIT 协议）改写。
排版参数与公文部件结构均取自原项目。

## 协议

[MIT](LICENSE)

本软件完全免费，承诺不含任何恶意代码。
