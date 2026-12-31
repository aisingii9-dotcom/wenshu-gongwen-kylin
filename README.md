<div align="center">

<img src="assets/wenshu-icon.png" width="96" alt="文枢图标">

# 文枢公文排版助手

**按《党政机关公文格式》（GB/T 9704—2012），一键排版。**

银河麒麟 · WPS for Mac · Word for Mac —— 三平台功能对齐，参数一致。

[下载安装包](https://github.com/aisingii9-dotcom/wenshu-gongwen-kylin/releases)（预发布）

</div>

![排版前后对比](screenshots/03-排版前后对比.png)

> 左：排版前　右：点击「一键排版」后

---

## 重点

- **一键排版**：自动识别主标题（含副标题）、主送机关、一至四级标题、正文、附件说明、落款与日期，一次完成版面、字体字号、段落间距、空白清理、断行合并、奇偶页页码。
- **Ctrl+Z 整组撤销**：一键排版和每个功能都是一步撤销，排错了按一次快捷键全退回，不留半截修改。
- **不弹窗**：通知类弹窗全部去掉，结果显示在状态栏；只有输入框和确认框保留。
- **图片排版**：插入的图片一键居中、限宽版心、自动加图题编号（图1、图2…）。
- **Apple 风格界面**：排版设置是 macOS 设置式分组卡片，开关式选项，支持深色模式；功能区图标按 SF Symbols 线性风格绘制。
- **纯本地**：无需联网，无后台服务，不含任何恶意代码。

| 平台 | 形态 | 安装包 |
|---|---|---|
| 银河麒麟 / Linux WPS | WPS JS 加载项 | `wenshu-gongwen-kylin_1.0.8_all.deb` |
| WPS for Mac | WPS JS 加载项（与 Linux 同一份代码） | `wenshu-gongwen-mac_1.0.8.dmg` |
| Microsoft Word for Mac | VBA 全局模板 + 原生 Swift 对话框 | `wenshu-word-mac-beta.zip` |

## 与原项目的不同

基于开源项目[小恐龙公文排版助手](https://github.com/xkonglong/gw)（MIT）改写。
原项目是 Windows 上的 Word/WPS VSTO 加载项；文枢不是移植，是为国产化与 Mac 场景重写的：

| | 原项目（小恐龙 gw） | 文枢 |
|---|---|---|
| 平台 | Windows Word/WPS | 银河麒麟 WPS、WPS for Mac、Word for Mac |
| 技术形态 | VSTO（.NET）加载项 | WPS JS 加载项 + Word VBA 模板 + Swift 原生对话框 |
| 安装 | Windows 安装程序 | DEB 包（arm64/x86_64 通用）、DMG、脚本；升级自动清旧版，不动其他加载项 |
| 撤销 | 逐项撤销 | **整组撤销**：一键排版一次 Ctrl+Z 全退回 |
| 弹窗 | 完成弹窗提示 | 通知零弹窗，状态栏反馈 |
| 图片 | 无专门处理 | 图片排版：居中、限宽、自动图题 |
| 联合署名 | 单行 | 联合发文机关最多 6 行，空行只在首行前 |
| 局部选区 | 整段改字体 | 只选小标题几个字时只改选中文字，不动段落 |
| 界面 | Windows 风格 | Apple HIG：分组卡片、开关、深色模式、SF 风格图标 |
| 设置 | 各平台独立 | 三平台同参数集（41 项），含页码位置、标题/附件/落款空行数 |
| 加密 | 明文输入框 | 掩码输入对话框 |

排版参数与公文部件结构（发文机关标志、函线、版记线、公章）取自原项目，在此致谢。

---

## 功能

### 功能区（四组，三平台一致）

![WPS 功能区](screenshots/01-WPS功能区.png)

![Word 功能区](screenshots/02-Word功能区.png)

**版面** — 一键排版、页面设置 ｜ 中文缩进、删页眉横线 ｜ 排版工具▾
（断行重排、换行符转回车、删除所有空白、删除空格（选定范围）、删除所有空行、
删除图片图表、删除超链接、中英文之间添加空格、标点英转中/中转英、颜色恢复自动、段落顶格）

**标题与正文** — 正文 ｜ 公文标题、一级标题 ｜ 二级标题、三级标题 ｜ 四级标题、字体▾ ｜
文字标记▾（着重号/隐藏文字）、编号转文字 ｜ 公文样式

**插入** — 插入日期、插入横页 ｜ 插入分页符、横线▾ ｜ 公文部件▾ ｜ 页码▾（国标外侧/居中）｜
符号▾（28 个常用符号 + 括号/圈号转换）｜ 图片排版、公章

**其他** — 副本▾（PDF/DOC/WPS/图片）｜ 限制编辑、文档加密▾ ｜ 使用说明、关于插件

带 ▾ 的按钮点任意位置都打开菜单。

### 识别细节

- 副标题（`——` 开头）独立成段居中，不会被断行重排合并进正文
- 段首空白按 Unicode 全集清理（全角空格、不换行空格、零宽空格等）
- 标题按钮与字体菜单支持局部选区
- 落款识别可关（设置里「识别落款」），关掉后日期落款按正文处理
- 取消插入发文机关时不改动文档

### 公文部件

单行/联合发文机关标志（红色 36 磅）、函线（2.25 磅）、装订线、版记线、公章（42mm）。

![公文部件](screenshots/05-公文部件版头.png)

### 排版设置

页边距、版心、行距、字体字号、一键排版选项、公章路径均可调，三平台参数一致。

![排版设置](screenshots/06-排版设置-Apple风格.png)

### 页码

国标外侧：单页码居右空一字、双页码居左空一字，`— 页码 —` 四号。也可切居中。

---

## 排版参数（默认值）

| 项目 | 默认值 |
|---|---|
| 纸张 | A4（210×297mm） |
| 页边距 | 上 37 / 下 35 / 左 28 / 右 26 mm |
| 页眉 / 页脚 | 15 / 24.7 mm |
| 版心 | 每页 22 行、每行 28 字 |
| 行距 | 固定值 30 磅（可改单倍贴网格） |
| 标题 | 方正小标宋简体 22 磅（二号） |
| 一级 / 二级标题 | 黑体 16 磅 / 楷体_GB2312 16 磅 |
| 三级 / 四级标题 | 仿宋_GB2312 16 磅（不加粗） |
| 正文 | 仿宋_GB2312 16 磅（三号） |
| 版记 / 页码 | 仿宋_GB2312 14 磅 / 宋体 14 磅（四号） |
| 西文 | Times New Roman |

文档要拿到 Windows 打开时，字体名在「页面设置」里保持标准名
（黑体、仿宋_GB2312、楷体_GB2312、方正小标宋简体）即可。

> WPS 字号只接受 0.5 磅步进，填 21.75 会被存成 21.5，请直接填 22 / 16 / 14。

---

## 安装

### 银河麒麟 / Linux WPS

DEB 包（推荐，`all` 架构，arm64 飞腾/鲲鹏与 x86_64 兆芯/海光通用）：

```bash
sudo dpkg -i wenshu-gongwen-kylin_1.0.8_all.deb
# 卸载
sudo dpkg -r wenshu-gongwen-kylin
```

或脚本安装（服务器版 RPM 系也用这个）：

```bash
git clone https://github.com/aisingii9-dotcom/wenshu-gongwen-kylin.git
cd wenshu-gongwen-kylin/addon
bash install.sh        # 需先关闭 WPS
bash uninstall.sh      # 卸载
```

安装位置 `~/.local/share/Kingsoft/wps/jsaddons/WenShu_1.0.8/`，升级自动清理旧版本目录，
不影响其他加载项。功能区「公文」页签消失时跑 `addon/fix.sh` 自检修复。

### WPS for Mac

下载 DMG 双击安装，或脚本：

```bash
git clone https://github.com/aisingii9-dotcom/wenshu-gongwen-kylin.git
cd wenshu-gongwen-kylin
bash mac/install-mac.sh
```

覆盖沙盒版/国际版/非沙盒版三个 jsaddons 位置，已有其他加载项合并保留。
装完完全退出 WPS（⌘Q）再重开。卸载 `bash mac/uninstall-mac.sh`。详见 [mac/README.md](mac/README.md)。

### Microsoft Word for Mac

下载 Release 的 `wenshu-word-mac-beta.zip` 解压，或克隆仓库：

```bash
cd wenshu-gongwen-kylin/word-mac
bash install-word-mac.sh   # 先完全退出 Word
```

装入 Word 启动模板目录，功能区出现「公文」页签，布局与 WPS 版一致。
宏安全保持「禁用所有宏并通知」即可，启动模板为受信任位置。
构建与避坑见 [word-mac/README.md](word-mac/README.md)。

### 运行环境

| 项目 | 要求 |
|---|---|
| 麒麟 | 桌面版 V10（Debian/Ubuntu 系，SP1 已实测）；WPS Office for Linux 12.x |
| Mac | macOS（Apple Silicon 已实测）；WPS Office for Mac / Word 16.x |

---

## 使用

打开公文 → 「公文」选项卡 → **一键排版**。示例见 `examples/`（排版前/排版后）。
详细说明见 [docs/使用说明.md](docs/使用说明.md)，安装卸载细节见
[docs/安装与卸载.md](docs/安装与卸载.md)。

## 目录结构

```
wenshu-gongwen-kylin/
├── addon/          WPS 加载项本体（麒麟 + Mac 共用）
│   ├── gw-core.js    排版核心库
│   ├── main.js       功能区按钮回调
│   ├── ribbon.xml    功能区定义
│   ├── pane.html/js  排版设置对话框
│   ├── install.sh / uninstall.sh / fix.sh
│   └── index.html    加载项入口
├── mac/            WPS for Mac 安装/卸载脚本
├── word-mac/       Word for Mac 版
│   ├── WenShuGW.dotm   已构建模板
│   ├── src/            VBA 源码 + customUI + 图标
│   ├── dialog/         原生对话框（Swift）
│   └── install-word-mac.sh
├── assets/         文枢图标（png / icns）
├── dist/           当前版本安装包（.deb / .dmg）
├── docs/           使用说明 / 安装与卸载 / 开发计划
├── examples/       示例文档（排版前 / 排版后）
├── screenshots/    截图
├── tests/          回归样本与校验脚本
├── CHANGELOG.md
└── LICENSE         MIT
```

## 开发与验证

回归：`tests/samples/` 样本（副标题/落款附件/多页页码/空白清理/联合署名）逐个一键排版后
`python3 tests/check_formatted.py <文件> <检查项>` 校验。
Word 与 WPS Mac 实测通过；麒麟实机持续验证中。

踩过的坑（细节见各平台 README）：

- WPS：常量在 `wps.Enum` 下；字号 0.5 磅步进；`<menu>` 不能带 `onAction`；
  改 ribbon 后清 CEF 缓存才生效
- Word Mac：VBA 源码必须 GBK 导入，UTF-8 会乱码且 customUI 静默失效；
  customUI 小按钮两行靠「成对 + 分隔线」强制换列，`boxStyle="vertical"` 被忽略；
  UndoRecord 内 `ReplaceAll` 必崩溃，逐个 `ReplaceOne` 才能整组撤销

## 已知限制

- 标题识别是启发式规则，正式发文前请通读校对分页与落款
- 表格内文字不参与一键排版
- 公章图片需在「页面设置」填完整路径
- WPS Linux 无整篇导出图片能力，图片副本会提示改用「文件 → 输出为图片」
- Word 版模板未签名；本机缺仿宋_GB2312/楷体_GB2312/方正小标宋简体时替代显示

## 致谢

基于[小恐龙公文排版助手](https://github.com/xkonglong/gw)（小恐龙工作室，MIT）改写，
排版参数与公文部件结构取自原项目。

## 协议

[MIT](LICENSE)。本软件完全免费，不含任何恶意代码。
