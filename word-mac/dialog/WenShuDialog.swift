// 文枢公文排版助手 — Mac Word 版原生对话框
// Word for Mac 的 VBA 不支持 UserForm，本程序提供等效的可视化对话框：
//   settings  排版设置（与 WPS 版 pane.html 同字段同默认值）
//   org       发文机关多行输入（stdin 首行标题，stdout 返回输入文本）
//   password  文档加密（掩码输入，stdout 返回 打开密码<TAB>修改密码）
//   pdf2png   整篇导出图片：PDF 逐页渲染 PNG（参数 pdf路径 输出目录）
// settings/org/password 的输入经 stdin 以 key=value 行传入，结果经 stdout 返回；
// 取消时退出码 2 且不输出。由 VBA 经 MacScript 调用，见 WenShuGW.bas。
import AppKit
import PDFKit
import Foundation

let args = CommandLine.arguments
let mode = args.count > 1 ? args[1] : "settings"

func readStdin() -> String {
    let data = FileHandle.standardInput.readDataToEndOfFile()
    return String(data: data, encoding: .utf8) ?? ""
}
func parseKV(_ s: String) -> [String: String] {
    var d: [String: String] = [:]
    for line in s.split(separator: "\n", omittingEmptySubsequences: false) {
        if let i = line.firstIndex(of: "=") {
            d[String(line[..<i])] = String(line[line.index(after: i)...])
        }
    }
    return d
}

// ---------------------------------------------------------------- pdf2png
if mode == "pdf2png" {
    guard args.count >= 4, let doc = PDFDocument(url: URL(fileURLWithPath: args[2])) else {
        FileHandle.standardError.write("pdf open failed\n".data(using: .utf8)!)
        exit(1)
    }
    let outDir = args[3]
    try? FileManager.default.createDirectory(atPath: outDir, withIntermediateDirectories: true)
    let scale: CGFloat = 200.0 / 72.0 // 200 dpi
    var n = 0
    for i in 0..<doc.pageCount {
        guard let page = doc.page(at: i) else { continue }
        let rect = page.bounds(for: .mediaBox)
        let w = Int(rect.width * scale), h = Int(rect.height * scale)
        guard let ctx = CGContext(data: nil, width: w, height: h, bitsPerComponent: 8,
                                  bytesPerRow: 0, space: CGColorSpaceCreateDeviceRGB(),
                                  bitmapInfo: CGImageAlphaInfo.premultipliedLast.rawValue) else { continue }
        ctx.setFillColor(CGColor(red: 1, green: 1, blue: 1, alpha: 1))
        ctx.fill(CGRect(x: 0, y: 0, width: w, height: h))
        ctx.scaleBy(x: scale, y: scale)
        page.draw(with: .mediaBox, to: ctx)
        guard let img = ctx.makeImage() else { continue }
        let rep = NSBitmapImageRep(cgImage: img)
        guard let png = rep.representation(using: .png, properties: [:]) else { continue }
        let name = String(format: "page-%02d.png", i + 1)
        try? png.write(to: URL(fileURLWithPath: outDir + "/" + name))
        n += 1
    }
    print(n)
    exit(n > 0 ? 0 : 1)
}

// ---------------------------------------------------------------- GUI 通用
let app = NSApplication.shared
app.setActivationPolicy(.regular)

func label(_ s: String, bold: Bool = false, size: CGFloat = 13) -> NSTextField {
    let f = NSTextField(labelWithString: s)
    f.font = bold ? NSFont.boldSystemFont(ofSize: size) : NSFont.systemFont(ofSize: size)
    return f
}
func textField(_ v: String, width: CGFloat = 90) -> NSTextField {
    let f = NSTextField(string: v)
    f.translatesAutoresizingMaskIntoConstraints = false
    f.widthAnchor.constraint(equalToConstant: width).isActive = true
    return f
}
func row(_ views: [NSView], spacing: CGFloat = 8) -> NSStackView {
    let s = NSStackView(views: views)
    s.orientation = .horizontal
    s.alignment = .centerY
    s.spacing = spacing
    return s
}
func col(_ views: [NSView], spacing: CGFloat = 7) -> NSStackView {
    let s = NSStackView(views: views)
    s.orientation = .vertical
    s.alignment = .leading
    s.spacing = spacing
    return s
}
// Apple HIG（apple-design skill）：分组标题用次级标签色小号半粗，强调色只给主操作与开关
let accent = NSColor(calibratedRed: 0.71, green: 0.14, blue: 0.09, alpha: 1) // 公文红 #B42318
func sectionTitle(_ s: String) -> NSTextField {
    let f = NSTextField(labelWithString: s)
    f.font = NSFont.systemFont(ofSize: 12, weight: .semibold)
    f.textColor = .secondaryLabelColor
    return f
}

class Dialog: NSObject, NSWindowDelegate {
    var window: NSWindow!
    var result: String? = nil
    var shownAt = Date()
    func show(_ content: NSView, title: String, width: CGFloat, height: CGFloat) -> String? {
        window = NSWindow(contentRect: NSRect(x: 0, y: 0, width: width, height: height),
                          styleMask: [.titled, .closable], backing: .buffered, defer: false)
        window.title = title
        window.contentView = content
        window.center()
        window.delegate = self
        window.level = .floating
        // 不设默认按钮：Word 功能区点击/回车事件漏进来时，
        // 文本框里的 Return 会触发默认按钮导致对话框秒确认（2026-12-27 实测）。
        window.defaultButtonCell = nil
        // 打开后 1.5 秒内禁用全部按钮：漏进来的点击/回车事件
        // 即使触发按钮也无动作（2026-12-27 设置对话框秒应用实测）。
        var buttons: [NSButton] = []
        func collect(_ v: NSView) {
            if let b = v as? NSButton, b.bezelStyle != .smallSquare { buttons.append(b) }
            for s in v.subviews { collect(s) }
        }
        collect(content)
        for b in buttons { b.isEnabled = false }
        app.activate(ignoringOtherApps: true)
        window.makeKeyAndOrderFront(nil)
        window.defaultButtonCell = nil
        shownAt = Date()
        DispatchQueue.main.asyncAfter(deadline: .now() + 1.5) {
            for b in buttons { b.isEnabled = true }
            self.window.defaultButtonCell = nil
        }
        app.run()
        return result
    }
    func finish(_ r: String?) {
        // Word 功能区点击/按键事件会漏进对话框（2026-12-27 实测秒确认/秒取消），
        // 打开后 1 秒内的确认与取消都视为误触忽略，用户不可能这么快看清并点击。
        if Date().timeIntervalSince(shownAt) < 1.5 { return }
        result = r
        app.stop(nil)
        // NSApplication.stop 后需投递一个事件才能退出 run loop
        let ev = NSEvent.otherEvent(with: .applicationDefined, location: .zero,
                                    modifierFlags: [], timestamp: 0, windowNumber: 0,
                                    context: nil, subtype: 0, data1: 0, data2: 0)
        if let ev = ev { app.postEvent(ev, atStart: true) }
    }
    func windowWillClose(_ notification: Notification) { finish(nil) }
}

// ---------------------------------------------------------------- settings
// 字段与默认值与 WPS 版 pane.html / gw-core.js DEFAULTS 一致
let defaults: [String: String] = [
    "top": "37", "bottom": "35", "left": "28", "right": "26", "header": "15", "footer": "24.7",
    "lines": "22", "chars": "28", "useGrid": "1",
    "lineSpacingMode": "fixed", "lineSpacingPt": "30",
    "sizeTitle": "22", "sizeHeading": "16", "sizeBody": "16", "sizeFoot": "14", "sizePage": "14",
    "sealPath": "",
    "fontTitle": "方正小标宋简体", "fontH1": "黑体", "fontH2": "楷体_GB2312",
    "fontH3": "仿宋_GB2312", "fontH4": "仿宋_GB2312", "fontBody": "仿宋_GB2312",
    "fontHead": "黑体", "fontSigner": "楷体_GB2312", "fontFoot": "仿宋_GB2312",
    "fontPage": "宋体", "fontLatin": "Times New Roman",
    "autoClean": "1", "autoPage": "1", "autoTitle": "1", "autoHeading": "1",
    "autoBody": "1", "autoIndent": "1", "autoSign": "1", "autoPageNumber": "1",
    "autoSpacing": "1",
    "pageNumberMode": "outside", "blankAfterTitle": "1",
    "blankBeforeAttach": "1", "blankBeforeSign": "2",
]

if mode == "settings" {
    let input = parseKV(readStdin())
    var cur = defaults
    for (k, v) in input where defaults[k] != nil { cur[k] = v }

    var fields: [String: NSTextField] = [:]
    var checks: [String: NSButton] = [:]
    func num(_ key: String, _ name: String, _ unit: String) -> NSView {
        let f = textField(cur[key] ?? "", width: 64)
        fields[key] = f
        let l = label(name); l.translatesAutoresizingMaskIntoConstraints = false
        l.widthAnchor.constraint(equalToConstant: 44).isActive = true
        return row([l, f, label(unit)])
    }
    func font(_ key: String, _ name: String) -> NSView {
        let f = textField(cur[key] ?? "", width: 170)
        fields[key] = f
        let l = label(name); l.translatesAutoresizingMaskIntoConstraints = false
        l.widthAnchor.constraint(equalToConstant: 76).isActive = true
        return row([l, f])
    }
    func chk(_ key: String, _ name: String) -> NSButton {
        let b = NSButton(checkboxWithTitle: name, target: nil, action: nil)
        b.contentTintColor = accent
        b.state = (cur[key] == "1") ? .on : .off
        checks[key] = b
        return b
    }

    let modePopup = NSPopUpButton(frame: .zero, pullsDown: false)
    modePopup.addItems(withTitles: ["固定值", "单倍（贴文档网格）"])
    modePopup.selectItem(at: cur["lineSpacingMode"] == "grid" ? 1 : 0)

    let pagePopup = NSPopUpButton(frame: .zero, pullsDown: false)
    pagePopup.addItems(withTitles: ["国标外侧（单右双左）", "居中"])
    pagePopup.selectItem(at: cur["pageNumberMode"] == "center" ? 1 : 0)
    let sealField = textField(cur["sealPath"] ?? "", width: 230)
    fields["sealPath"] = sealField

    let dlg = Dialog()
    class Actions: NSObject {
        var dlg: Dialog!
        var fields: [String: NSTextField] = [:]
        var checks: [String: NSButton] = [:]
        var modePopup: NSPopUpButton!
        var pagePopup: NSPopUpButton!
        var sealField: NSTextField!
        @objc func browse() {
            let p = NSOpenPanel()
            p.allowedContentTypes = [.png, .jpeg]
            p.allowsMultipleSelection = false
            if p.runModal() == .OK, let u = p.url { sealField.stringValue = u.path }
        }
        @objc func reset() {
            for (k, f) in fields { f.stringValue = defaults[k] ?? "" }
            for (k, b) in checks { b.state = (defaults[k] == "1") ? .on : .off }
            modePopup.selectItem(at: 0)
            pagePopup.selectItem(at: 0)
        }
        @objc func cancel() { dlg.finish(nil) }
        @objc func apply() {
            var out: [String: String] = [:]
            for (k, f) in fields { out[k] = f.stringValue.trimmingCharacters(in: .whitespaces) }
            for (k, b) in checks { out[k] = (b.state == .on) ? "1" : "0" }
            out["lineSpacingMode"] = modePopup.indexOfSelectedItem == 1 ? "grid" : "fixed"
            out["pageNumberMode"] = pagePopup.indexOfSelectedItem == 1 ? "center" : "outside"
            if let err = validate(out) {
                let a = NSAlert()
                a.messageText = err
                a.alertStyle = .warning
                a.runModal()
                return
            }
            let s = out.keys.sorted().map { "\($0)=\(out[$0]!)" }.joined(separator: "\n")
            dlg.finish(s)
        }
        func validate(_ c: [String: String]) -> String? {
            // 与 WPS 版 pane.js validate 同规则
            for k in ["top", "bottom", "left", "right", "header", "footer"] {
                guard let v = Double(c[k] ?? ""), v >= 0, v <= 150 else {
                    return "页边距应在 0–150 毫米之间（\(k)）。"
                }
            }
            guard let lines = Double(c["lines"] ?? ""), lines >= 1, lines <= 60 else {
                return "每页行数应在 1–60 之间。"
            }
            guard let chars = Double(c["chars"] ?? ""), chars >= 1, chars <= 80 else {
                return "每行字数应在 1–80 之间。"
            }
            for k in ["sizeTitle", "sizeHeading", "sizeBody", "sizeFoot", "sizePage"] {
                guard let v = Double(c[k] ?? ""), v >= 1, v <= 200 else {
                    return "字号应在 1–200 磅之间。"
                }
                if abs(v * 2 - (v * 2).rounded()) > 0.001 {
                    return "字号必须是 0.5 磅的整数倍（当前 \(v)）。"
                }
            }
            if c["lineSpacingMode"] == "fixed" {
                guard let v = Double(c["lineSpacingPt"] ?? ""), v >= 1, v <= 200 else {
                    return "行距应在 1–200 磅之间。"
                }
            }
            if (c["fontBody"] ?? "").isEmpty { return "正文字体不能为空。" }
            if (c["fontTitle"] ?? "").isEmpty { return "标题字体不能为空。" }
            return nil
        }
    }
    let act = Actions()
    act.dlg = dlg; act.fields = fields; act.checks = checks
    act.modePopup = modePopup; act.pagePopup = pagePopup; act.sealField = sealField
    let browseBtn = NSButton(title: "浏览…", target: act, action: #selector(Actions.browse))

    let leftCol = col([
        sectionTitle("页边距（毫米）"),
        row([num("top", "上", "mm"), num("bottom", "下", "mm")], spacing: 18),
        row([num("left", "左", "mm"), num("right", "右", "mm")], spacing: 18),
        row([num("header", "页眉", "mm"), num("footer", "页脚", "mm")], spacing: 18),
        sectionTitle("版心"),
        row([num("lines", "行", "行/页"), num("chars", "字", "字/行")], spacing: 18),
        chk("useGrid", "启用公文版式（文档网格）"),
        label("公文标准为每页 22 行、每行 28 字。", size: 11),
        sectionTitle("行距"),
        row([label("方式"), modePopup]),
        num("lineSpacingPt", "行距", "磅（固定值常用 28–30）"),
        sectionTitle("字号（磅）"),
        row([num("sizeTitle", "标题", ""), num("sizeHeading", "层级", "")], spacing: 18),
        row([num("sizeBody", "正文", ""), num("sizeFoot", "版记", "")], spacing: 18),
        num("sizePage", "页码", ""),
        label("二号 22、三号 16、四号 14；字号须为 0.5 磅整数倍。", size: 11),
        sectionTitle("公章图片"),
        row([sealField, browseBtn]),
        label("公章图片完整路径（PNG / JPG），留空表示未设置。", size: 11),
    ], spacing: 8)

    let rightCol = col([
        sectionTitle("字体"),
        font("fontTitle", "标题"), font("fontH1", "一级标题"), font("fontH2", "二级标题"),
        font("fontH3", "三级标题"), font("fontH4", "四级标题"), font("fontBody", "正文"),
        font("fontHead", "版头/密级"), font("fontSigner", "签发人"), font("fontFoot", "版记"),
        font("fontPage", "页码"), font("fontLatin", "西文字体"),
        label("填本机已安装字体名；到 Windows 打开可改回标准名。", size: 11),
        sectionTitle("一键排版选项"),
        chk("autoClean", "清理（软回车转段落、删多余空格与空行）"),
        chk("autoPage", "版面设置与公文样式"),
        chk("autoTitle", "识别并设置主标题"),
        chk("autoHeading", "识别并设置层级标题"),
        chk("autoBody", "设置正文格式"),
        chk("autoIndent", "正文首行缩进 2 字符"),
        chk("autoSign", "识别落款（署名与成文日期）"),
        chk("autoSpacing", "段落间距（标题后/附件前/落款前空行）"),
        chk("autoPageNumber", "插入页码"),
        row([label("默认页码位置"), pagePopup]),
        sectionTitle("段落空行数"),
        row([num("blankAfterTitle", "标题后", "行"), num("blankBeforeAttach", "附件前", "行")], spacing: 18),
        num("blankBeforeSign", "落款前", "行"),
    ], spacing: 6)
    act.fields = fields; act.checks = checks

    let resetBtn = NSButton(title: "恢复默认", target: act, action: #selector(Actions.reset))
    let cancelBtn = NSButton(title: "取消", target: act, action: #selector(Actions.cancel))
    cancelBtn.keyEquivalent = "\u{1b}"
    let applyBtn = NSButton(title: "应用并保存", target: act, action: #selector(Actions.apply))
    applyBtn.bezelColor = accent
    let spacer = NSView()
    spacer.setContentHuggingPriority(.defaultLow, for: .horizontal)
    let foot = row([spacer, resetBtn, cancelBtn, applyBtn], spacing: 10)
    foot.translatesAutoresizingMaskIntoConstraints = false

    let cols = NSStackView(views: [leftCol, rightCol])
    cols.orientation = .horizontal
    cols.alignment = .top
    cols.spacing = 36
    let root = col([cols, foot], spacing: 14)
    root.edgeInsets = NSEdgeInsets(top: 16, left: 20, bottom: 14, right: 20)
    foot.widthAnchor.constraint(equalTo: cols.widthAnchor).isActive = true

    if let r = dlg.show(root, title: "排版设置", width: 860, height: 720) {
        print(r)
        exit(0)
    }
    exit(2)
}

// ---------------------------------------------------------------- org
if mode == "org" {
    let input = readStdin()
    let lines = input.split(separator: "\n", omittingEmptySubsequences: false).map(String.init)
    let title = lines.first ?? "发文机关"
    let hint = lines.count > 1 ? lines[1] : ""
    let dlg = Dialog()
    class OrgActions: NSObject {
        var dlg: Dialog!
        var textView: NSTextView!
        @objc func ok() { dlg.finish(textView.string) }
        @objc func cancel() { dlg.finish(nil) }
    }
    let act = OrgActions(); act.dlg = dlg
    let scroll = NSScrollView(frame: NSRect(x: 0, y: 0, width: 420, height: 130))
    scroll.hasVerticalScroller = true
    scroll.borderType = .bezelBorder
    let tv = NSTextView(frame: scroll.bounds)
    tv.font = NSFont.systemFont(ofSize: 15)
    tv.isRichText = false
    scroll.documentView = tv
    act.textView = tv
    let okBtn = NSButton(title: "插入", target: act, action: #selector(OrgActions.ok))
    okBtn.bezelColor = accent
    okBtn.keyEquivalent = "\r"
    okBtn.keyEquivalentModifierMask = .command
    let cancelBtn = NSButton(title: "取消", target: act, action: #selector(OrgActions.cancel))
    cancelBtn.keyEquivalent = "\u{1b}"
    let spacer = NSView(); spacer.setContentHuggingPriority(.defaultLow, for: .horizontal)
    let root = col([label(hint), scroll, row([label("⌘↩ 确认", size: 11), spacer, cancelBtn, okBtn])], spacing: 10)
    root.edgeInsets = NSEdgeInsets(top: 14, left: 16, bottom: 12, right: 16)
    if let r = dlg.show(root, title: title, width: 460, height: 240) {
        print(r)
        exit(0)
    }
    exit(2)
}

// ---------------------------------------------------------------- password
if mode == "password" {
    _ = readStdin()
    let dlg = Dialog()
    class PwActions: NSObject {
        var dlg: Dialog!
        var openField: NSSecureTextField!
        var writeField: NSSecureTextField!
        @objc func ok() { dlg.finish(openField.stringValue + "\t" + writeField.stringValue) }
        @objc func cancel() { dlg.finish(nil) }
    }
    let act = PwActions(); act.dlg = dlg
    let openF = NSSecureTextField(string: "")
    openF.translatesAutoresizingMaskIntoConstraints = false
    openF.widthAnchor.constraint(equalToConstant: 240).isActive = true
    let writeF = NSSecureTextField(string: "")
    writeF.translatesAutoresizingMaskIntoConstraints = false
    writeF.widthAnchor.constraint(equalToConstant: 240).isActive = true
    act.openField = openF; act.writeField = writeF
    let l1 = label("打开密码"); l1.translatesAutoresizingMaskIntoConstraints = false
    l1.widthAnchor.constraint(equalToConstant: 70).isActive = true
    let l2 = label("修改密码"); l2.translatesAutoresizingMaskIntoConstraints = false
    l2.widthAnchor.constraint(equalToConstant: 70).isActive = true
    let okBtn = NSButton(title: "设置密码", target: act, action: #selector(PwActions.ok))
    okBtn.bezelColor = accent
    let cancelBtn = NSButton(title: "取消", target: act, action: #selector(PwActions.cancel))
    cancelBtn.keyEquivalent = "\u{1b}"
    let spacer = NSView(); spacer.setContentHuggingPriority(.defaultLow, for: .horizontal)
    let root = col([
        label("留空表示不设置该密码。请务必记住，丢失后文档将无法打开。", size: 12),
        row([l1, openF]), row([l2, writeF]),
        row([spacer, cancelBtn, okBtn]),
    ], spacing: 10)
    root.edgeInsets = NSEdgeInsets(top: 14, left: 16, bottom: 12, right: 16)
    if let r = dlg.show(root, title: "文档加密", width: 400, height: 180) {
        print(r)
        exit(0)
    }
    exit(2)
}

FileHandle.standardError.write("unknown mode\n".data(using: .utf8)!)
exit(1)
