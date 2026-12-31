#!/usr/bin/env python3
"""文枢功能区图标：SF Symbols 线性风格（apple-design），程序绘制保证统一。
256 画布超采样，输出 64（大按钮）/32（小按钮）两档 PNG 到 src/images/。
色板：墨 #2F3742 / 灰 #8A94A6 / 公文红 #B42318（点缀）/ 浅灰填充 #EEF1F5。
"""
import os
from PIL import Image, ImageDraw, ImageFont

S = 256
INK = (29, 29, 31, 255)
GRAY = (134, 134, 139, 255)
RED = (180, 35, 24, 255)
FILL = (255, 255, 255, 255)
REDFILL = (253, 236, 234, 255)
W = 13          # 主线宽（256 画布）
W2 = 11         # 次线宽

def canvas():
    im = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    return im, ImageDraw.Draw(im)

def line(d, pts, fill=INK, w=W):
    d.line(pts, fill=fill, width=w, joint="curve")
    r = w / 2
    for x, y in (pts[0], pts[-1]):
        d.ellipse([x - r, y - r, x + r, y + r], fill=fill)

def rrect(d, box, rad=18, outline=INK, w=W, fill=None):
    d.rounded_rectangle(box, radius=rad, outline=outline, width=w, fill=fill)

def doc(d, x0=62, y0=34, x1=194, y1=222, fold=42, fill=FILL):
    """文档轮廓（右上折角）。"""
    d.polygon([(x0, y0), (x1 - fold, y0), (x1, y0 + fold), (x1, y1), (x0, y1)], fill=fill)
    line(d, [(x0, y1), (x0, y0), (x1 - fold, y0)])
    line(d, [(x1 - fold, y0), (x1 - fold, y0 + fold), (x1, y0 + fold)])
    line(d, [(x1, y0 + fold), (x1, y1), (x0, y1)])

def textlines(d, x0, x1, ys, fill=GRAY, w=W2):
    for y in ys:
        line(d, [(x0, y), (x1, y)], fill=fill, w=w)

def font(size):
    for p in ("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
              "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"):
        if os.path.exists(p):
            return ImageFont.truetype(p, size)
    return ImageFont.load_default()

# ---------------- 各图标 ----------------
def gwAuto():
    im, d = canvas(); doc(d, 52, 34, 178, 222)
    textlines(d, 78, 150, [86, 122])
    d.polygon([(196, 118), (148, 196), (182, 196), (164, 244), (224, 158), (188, 158)], fill=RED)
    return im

def gwPaper():
    im, d = canvas(); doc(d, 48, 34, 172, 222)
    textlines(d, 74, 146, [86, 122, 158])
    cx, cy, r = 186, 186, 34
    d.ellipse([cx - r, cy - r, cx + r, cy + r], fill=(255, 255, 255, 255), outline=INK, width=W)
    for dx, dy in [(0, -46), (0, 46), (-46, 0), (46, 0), (-33, -33), (33, 33), (-33, 33), (33, -33)]:
        line(d, [(cx + dx * 0.72, cy + dy * 0.72), (cx + dx, cy + dy)], w=W2)
    d.ellipse([cx - 12, cy - 12, cx + 12, cy + 12], fill=RED)
    return im

def gwIndent():
    im, d = canvas()
    line(d, [(52, 62), (204, 62)])
    line(d, [(116, 118), (204, 118)], fill=GRAY)
    line(d, [(52, 174), (204, 174)], fill=GRAY)
    line(d, [(52, 118), (92, 118)], fill=RED)
    d.polygon([(92, 100), (92, 136), (118, 118)], fill=RED)
    return im

def gwHeadNoLine():
    im, d = canvas(); doc(d, 62, 34, 194, 222)
    line(d, [(88, 84), (168, 84)], fill=RED)
    line(d, [(96, 64), (160, 104)], fill=RED, w=W2)
    textlines(d, 88, 168, [140, 176])
    return im

def gwFmtMenu():
    im, d = canvas()
    line(d, [(66, 200), (168, 84)], w=17)
    for (x, y, r) in [(196, 52, 10), (228, 96, 8), (172, 116, 7), (216, 150, 6)]:
        d.ellipse([x - r, y - r, x + r, y + r], fill=RED)
    line(d, [(188, 66), (204, 38)], fill=RED, w=W2)
    line(d, [(200, 84), (230, 76)], fill=RED, w=W2)
    return im

def gwTitle():
    im, d = canvas()
    line(d, [(58, 58), (198, 58)], w=19)
    line(d, [(128, 58), (128, 176)], w=19)
    line(d, [(66, 216), (190, 216)], fill=RED)
    return im

def gwBody():
    im, d = canvas()
    line(d, [(96, 56), (204, 56)])
    for y in (110, 164):
        line(d, [(52, y), (204, y)], fill=GRAY)
    line(d, [(52, 218), (150, 218)], fill=GRAY)
    return im

def _heading(num):
    im, d = canvas()
    d.text((44, 44), num, font=font(88), fill=RED)
    line(d, [(128, 74), (212, 74)])
    line(d, [(128, 128), (212, 128)], fill=GRAY)
    line(d, [(52, 190), (212, 190)], fill=GRAY)
    return im

def gwH1(): return _heading("1")
def gwH2(): return _heading("2")
def gwH3(): return _heading("3")
def gwH4(): return _heading("4")

def gwFlatten():
    im, d = canvas()
    line(d, [(44, 52), (44, 204)], fill=RED)
    textlines(d, 44, 212, [84, 128, 172])
    return im

def gwFontMenu():
    im, d = canvas()
    d.text((36, 52), "A", font=font(150), fill=INK)
    d.text((146, 116), "a", font=font(104), fill=RED)
    return im

def gwMarkMenu():
    im, d = canvas()
    line(d, [(52, 84), (204, 84)])
    line(d, [(52, 140), (204, 140)], fill=GRAY)
    for x in (76, 128, 180):
        d.ellipse([x - 9, 178, x + 9, 196], fill=RED)
    return im

def gwNum2Txt():
    im, d = canvas()
    d.text((40, 58), "1.", font=font(84), fill=GRAY)
    line(d, [(128, 100), (178, 100)], fill=RED)
    d.polygon([(178, 84), (178, 116), (206, 100)], fill=RED)
    line(d, [(52, 190), (204, 190)])
    return im

def gwStyle():
    im, d = canvas(); doc(d, 62, 34, 194, 222)
    d.text((92, 66), "S", font=font(92), fill=RED)
    textlines(d, 88, 168, [178])
    return im

def gwDate():
    im, d = canvas()
    rrect(d, [44, 58, 212, 220], rad=20, fill=FILL)
    line(d, [(44, 108), (212, 108)], fill=RED)
    for x in (84, 172):
        line(d, [(x, 36), (x, 76)], w=17)
    for x in (84, 128, 172):
        for y in (142, 182):
            d.ellipse([x - 8, y - 8, x + 8, y + 8], fill=GRAY)
    return im

def gwInsertPaper():
    im, d = canvas()
    rrect(d, [34, 66, 222, 190], rad=16, fill=FILL)
    textlines(d, 62, 194, [106, 146])
    return im

def gwPageBreak():
    im, d = canvas(); doc(d, 62, 30, 194, 226)
    for x in range(84, 176, 26):
        line(d, [(x, 128), (x + 14, 128)], fill=RED, w=W2)
    textlines(d, 88, 168, [82, 176])
    return im

def gwLineMenu():
    im, d = canvas()
    line(d, [(44, 92), (212, 92)], fill=RED, w=17)
    line(d, [(44, 150), (212, 150)], fill=GRAY)
    line(d, [(44, 196), (212, 196)], fill=GRAY, w=W2)
    return im

def gwPartsMenu():
    im, d = canvas()
    line(d, [(52, 66), (204, 66)], fill=RED, w=19)
    line(d, [(44, 104), (212, 104)], fill=RED)
    textlines(d, 64, 192, [152, 194])
    return im

def gwPageNumMenu():
    im, d = canvas()
    rrect(d, [58, 58, 198, 198], rad=22, fill=FILL)
    d.text((104, 76), "1", font=font(104), fill=INK)
    line(d, [(38, 128), (58, 128)], fill=RED)
    line(d, [(198, 128), (218, 128)], fill=RED)
    return im

def gwSymbolMenu():
    im, d = canvas()
    d.text((62, 36), "Ω", font=font(176), fill=INK)
    return im

def gwSeal():
    im, d = canvas()
    line(d, [(128, 36), (128, 96)], w=19)
    d.ellipse([104, 24, 152, 72], outline=INK, width=W)
    rrect(d, [56, 104, 200, 150], rad=14, fill=REDFILL, outline=RED)
    d.ellipse([76, 168, 180, 240], outline=RED, width=W)
    d.text((106, 178), "★", font=font(52), fill=RED)
    return im

def gwCopyMenu():
    im, d = canvas()
    rrect(d, [88, 52, 210, 224], rad=16, outline=GRAY, fill=FILL)
    rrect(d, [44, 34, 166, 206], rad=16, fill=(255, 255, 255, 255))
    textlines(d, 68, 142, [84, 122, 160])
    return im

def gwProtect():
    im, d = canvas()
    pts = [(128, 34), (198, 60), (198, 118), (186, 162), (158, 198), (128, 220),
           (98, 198), (70, 162), (58, 118), (58, 60)]
    d.polygon(pts, fill=FILL)
    line(d, pts + [pts[0]])
    line(d, [(96, 128), (120, 152), (164, 102)], fill=RED, w=17)
    return im

def gwPwdMenu():
    im, d = canvas()
    d.arc([78, 30, 178, 140], start=180, end=360, fill=INK, width=W)
    rrect(d, [56, 108, 200, 224], rad=20, fill=FILL)
    d.ellipse([114, 140, 142, 168], fill=RED)
    line(d, [(128, 162), (128, 194)], fill=RED, w=17)
    return im

def gwHelp():
    im, d = canvas()
    d.ellipse([44, 44, 212, 212], outline=INK, width=W)
    d.text((104, 66), "?", font=font(112), fill=RED)
    return im

def gwAbout():
    im, d = canvas()
    d.ellipse([44, 44, 212, 212], outline=INK, width=W)
    d.ellipse([116, 74, 140, 98], fill=RED)
    line(d, [(128, 118), (128, 182)], w=19)
    return im


def gwImageFormat():
    im, d = canvas()
    rrect(d, [40, 56, 216, 200], rad=16)
    d.ellipse([76, 88, 108, 120], outline=RED, width=W)
    line(d, [(52, 188), (118, 128), (156, 164), (182, 140), (206, 188)], fill=INK, w=W)
    return im

ICONS = {k: v for k, v in list(globals().items()) if k.startswith("gw") and callable(v)}

def main():
    here = os.path.dirname(os.path.abspath(__file__))
    out = os.path.join(here, "..", "src", "images")
    os.makedirs(out, exist_ok=True)
    for name, fn in sorted(ICONS.items()):
        im = fn()
        im.resize((64, 64), Image.LANCZOS).save(os.path.join(out, name + ".png"))
        im.resize((32, 32), Image.LANCZOS).save(os.path.join(out, name + "-small.png"))
    # 总览图（自检用，不进包）
    names = sorted(ICONS)
    cols, cell = 7, 150
    rows = (len(names) + cols - 1) // cols
    sheet = Image.new("RGB", (cols * cell, rows * cell), (255, 255, 255))
    sd = ImageDraw.Draw(sheet)
    for i, name in enumerate(names):
        x, y = (i % cols) * cell, (i // cols) * cell
        sheet.paste(ICONS[name]().resize((96, 96), Image.LANCZOS), (x + 27, y + 12),
                    ICONS[name]().resize((96, 96), Image.LANCZOS))
        sd.text((x + 12, y + 118), name, font=font(19), fill=(60, 60, 60))
    sheet.save("/tmp/wenshu-icons-overview.png")
    print(f"{len(names)} icons -> {out}; overview /tmp/wenshu-icons-overview.png")

if __name__ == "__main__":
    main()
