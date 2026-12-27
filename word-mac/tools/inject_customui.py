#!/usr/bin/env python3
"""把 customUI.xml 注入 Word 另存的 .dotm（zip 包），生成带「公文」选项卡的模板。

用法: python3 inject_customui.py <输入.dotm> <customUI.xml> <输出.dotm> [images目录]
images 目录中的 .png 以文件名（去扩展名）为 image id 注入 customUI/images/，
customUI.xml 中 image="<id>" 引用；关系写 customUI/_rels/customUI.xml.rels。

Word for Mac 已验证的关键修正（2026-12-27 实测，Word 16.118.1；出错时 Mac 静默不显示）：
1. [Content_Types].xml 不要加 customUI 的 Override（靠 Default Extension="xml" 即可）；
   加了 application/vnd.ms-office.customui+xml 的 Override 会导致选项卡不显示。
2. _rels/.rels 中 customUI 关系 Id 用 "customUIRelID"，Target="customUI/customUI.xml"，
   Type="http://schemas.microsoft.com/office/2006/relationships/ui/extensibility"。
3. customUI.xml 不要带 XML 声明（<?xml ...?>），直接以 <customUI ...> 开头；
   命名空间用 2006 版 http://schemas.microsoft.com/office/2006/01/customui。
4. tab 加 insertBeforeMso="TabInsert"。
5. 裸 <menu> 放在 group 里会导致整个选项卡不显示；菜单必须包进 <splitButton>
   （主按钮 + <menu>），且 <menu> 内部不能有 <separator>（group 层 separator 可以）。
6. 补 customUI/_rels/customUI.xml.rels 空关系部件。
7. _rels/.rels 与 [Content_Types].xml 用字符串插入保留 Word 原生格式，不做 XML 重序列化。
"""
import sys, zipfile, os, re

CUSTOMUI_TYPE = "http://schemas.microsoft.com/office/2006/relationships/ui/extensibility"
EMPTY_RELS = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
              '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>')

def main():
    src, ui_path, dst = sys.argv[1], sys.argv[2], sys.argv[3]
    images_dir = sys.argv[4] if len(sys.argv) > 4 else None
    images = []
    if images_dir:
        for fn in sorted(os.listdir(images_dir)):
            if fn.lower().endswith(".png"):
                images.append((fn[:-4], os.path.join(images_dir, fn)))
    ui_xml = open(ui_path, "rb").read()
    # 去掉 XML 声明（Mac 修正 3）
    ui_xml = re.sub(rb'^\s*<\?xml[^>]*\?>\s*', b'', ui_xml)
    zin = zipfile.ZipFile(src)
    names = zin.namelist()
    assert "word/vbaProject.bin" in names, "输入文件没有 vbaProject.bin，不是含宏模板"

    # --- _rels/.rels：字符串插入关系（Mac 修正 2、7）---
    rels = zin.read("_rels/.rels").decode("utf-8")
    rels = re.sub(r'<Relationship[^>]*ui/extensibility[^>]*/>', '', rels)
    rel_el = (f'<Relationship Id="customUIRelID" Type="{CUSTOMUI_TYPE}" '
              f'Target="customUI/customUI.xml"/>')
    assert "</Relationships>" in rels
    rels = rels.replace("</Relationships>", rel_el + "</Relationships>")

    # --- [Content_Types].xml：只删旧 Override，不加新 Override（Mac 修正 1）---
    ct = zin.read("[Content_Types].xml").decode("utf-8")
    ct = re.sub(r'<Override PartName="/customUI/customUI(14)?\.xml"[^>]*/>', '', ct)
    if images and 'Extension="png"' not in ct:
        ct = ct.replace("</Types>",
                        '<Default Extension="png" ContentType="image/png"/></Types>')

    skip = {"_rels/.rels", "[Content_Types].xml",
            "customUI/customUI.xml", "customUI/_rels/customUI.xml.rels",
            "customUI/customUI14.xml", "customUI/_rels/customUI14.xml.rels"}
    skip |= {n for n in names if n.startswith("customUI/images/")}
    tmp = dst + ".tmp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        zout.writestr("[Content_Types].xml", ct)
        zout.writestr("_rels/.rels", rels)
        for item in zin.infolist():
            if item.filename in skip:
                continue
            zout.writestr(item, zin.read(item.filename))
        zout.writestr("customUI/customUI.xml", ui_xml)
        if images:
            rel_els = "".join(
                f'<Relationship Id="{i}" '
                f'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
                f'Target="images/{i}.png"/>' for i, _ in images)
            ui_rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
                       '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                       + rel_els + "</Relationships>")
            zout.writestr("customUI/_rels/customUI.xml.rels", ui_rels)
            for i, path in images:
                zout.write(path, f"customUI/images/{i}.png")
        else:
            zout.writestr("customUI/_rels/customUI.xml.rels", EMPTY_RELS)
    os.replace(tmp, dst)
    print(f"OK: {dst} ({os.path.getsize(dst)} bytes)")

if __name__ == "__main__":
    main()
