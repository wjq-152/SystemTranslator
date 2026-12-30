# -*- coding: utf-8 -*-
"""Generate src/app.ico (same blue '译' mark as the tray icon) and a size preview."""
import os
from PIL import Image, ImageDraw, ImageFont

ROOT = r"D:\AI\deepseek\translator"
OUT_ICO = os.path.join(ROOT, "src", "app.ico")
OUT_PREVIEW = os.path.join(ROOT, "docs", "app_icon_preview.png")
REGULAR_FONT = r"C:\Windows\Fonts\msyhbd.ttc"
SIZES = [16, 20, 24, 32, 40, 48, 64, 128, 256]
BLUE = (37, 99, 235, 255)
WHITE = (255, 255, 255, 255)


def draw_icon(size):
    # Supersample for small sizes so glyph edges stay smooth after downscaling.
    scale = 1 if size >= 64 else 4
    w = size * scale
    img = Image.new("RGBA", (w, w), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    inset = max(scale, int(round(w * 0.03)))
    radius = int(round(w * 0.25))
    d.rounded_rectangle((inset, inset, w - inset, w - inset), radius=radius, fill=BLUE)
    font_size = int(round(w * 0.56))
    font = ImageFont.truetype(REGULAR_FONT, font_size)
    d.text((w / 2, w * 0.535), "译", font=font, fill=WHITE, anchor="mm")
    if scale > 1:
        img = img.resize((size, size), Image.Resampling.LANCZOS)
    return img


def main():
    master = draw_icon(256)
    master.save(OUT_ICO, format="ICO", sizes=[(s, s) for s in SIZES])

    # Preview: actual pixels plus an enlarged row on light and dark backgrounds.
    W, H = 1000, 420
    canvas = Image.new("RGB", (W, H), "#F5F7FA")
    d = ImageDraw.Draw(canvas)
    label_font = ImageFont.truetype(r"C:\Windows\Fonts\msyh.ttc", 22)
    small_font = ImageFont.truetype(r"C:\Windows\Fonts\msyh.ttc", 18)
    d.text((40, 24), "app.ico 实际尺寸（浅色 / 深色背景）", font=label_font, fill="#1F2937")
    d.rectangle((40, 70, 710, 160), fill="#FFFFFF", outline="#DCE3EC")
    d.rectangle((40, 180, 710, 270), fill="#1F2937", outline="#0F172A")
    x = 64
    for size in [16, 20, 24, 32, 40, 48, 64]:
        icon = draw_icon(size)
        canvas.paste(icon, (x, 70 + (90 - size) // 2), icon)
        canvas.paste(icon, (x, 180 + (90 - size) // 2), icon)
        d.text((x, 286), str(size), font=small_font, fill="#4B5563")
        x += 88

    d.rounded_rectangle((735, 50, 970, 360), radius=18, fill="#FFFFFF", outline="#DCE3EC")
    big = draw_icon(256).resize((192, 192), Image.Resampling.LANCZOS)
    canvas.paste(big, (756, 74), big)
    d.text((780, 286), "256 px 放大预览", font=small_font, fill="#4B5563")
    d.text((40, 330), "颜色：#2563EB ｜ 白色「译」｜ 圆角方形\n与程序运行时的托盘图标保持一致", font=label_font, fill="#374151")
    canvas.save(OUT_PREVIEW)
    print("saved", OUT_ICO, OUT_PREVIEW)


if __name__ == "__main__":
    main()
