# -*- coding: utf-8 -*-
"""生成 PWA 图标（渐变 + “校”字 + 绿色对勾）。"""
import os

from PIL import Image, ImageDraw, ImageFont

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(os.path.dirname(HERE), "www", "icons")
os.makedirs(OUT, exist_ok=True)

SIZE = 1024
FONT_CANDIDATES = [
    r"C:\Windows\Fonts\msyhbd.ttc",
    r"C:\Windows\Fonts\msyh.ttc",
    r"C:\Windows\Fonts\simhei.ttf",
    r"C:\Windows\Fonts\Deng.ttf",
]


def pick_font(size):
    for path in FONT_CANDIDATES:
        if os.path.exists(path):
            try:
                return ImageFont.truetype(path, size)
            except OSError:
                continue
    return ImageFont.load_default()


def lerp(a, b, t):
    return tuple(int(round(a[i] + (b[i] - a[i]) * t)) for i in range(3))


def gradient(size, start, end):
    image = Image.new("RGB", (size, size))
    draw = ImageDraw.Draw(image)
    for y in range(size):
        for_t = y / (size - 1)
        row = lerp(start, end, for_t)
        draw.line([(0, y), (size, y)], fill=row)
    return image


def rounded_mask(size, radius):
    mask = Image.new("L", (size, size), 0)
    draw = ImageDraw.Draw(mask)
    draw.rounded_rectangle([0, 0, size - 1, size - 1], radius=radius, fill=255)
    return mask


def build(size, padding_ratio, rounded_ratio, path):
    canvas = gradient(size, (23, 50, 111), (47, 95, 208))
    # 右下角绿色光晕
    glow = Image.new("RGB", (size, size), (16, 185, 129))
    glow_mask = Image.new("L", (size, size), 0)
    gd = ImageDraw.Draw(glow_mask)
    gd.ellipse([size * 0.52, size * 0.52, size * 1.25, size * 1.25], fill=70)
    canvas = Image.composite(glow, canvas, glow_mask)

    draw = ImageDraw.Draw(canvas)
    # 顶部柔光
    highlight = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    hd = ImageDraw.Draw(highlight)
    hd.ellipse([-size * 0.35, -size * 0.55, size * 0.75, size * 0.35],
               fill=(255, 255, 255, 38))
    canvas = Image.alpha_composite(canvas.convert("RGBA"), highlight).convert("RGB")

    draw = ImageDraw.Draw(canvas)
    font_size = int(size * (0.42 - padding_ratio * 0.45))
    font = pick_font(font_size)
    text = "校"
    box = draw.textbbox((0, 0), text, font=font)
    tw, th = box[2] - box[0], box[3] - box[1]
    tx = size * (0.455 - padding_ratio * 0.05) - tw / 2 - box[0]
    ty = size * (0.445 - padding_ratio * 0.05) - th / 2 - box[1]
    draw.text((tx, ty), text, font=font, fill=(255, 255, 255))

    # 右下角对勾徽章
    badge_r = size * (0.105 + padding_ratio * 0.02)
    cx, cy = size * 0.785, size * 0.785
    draw.ellipse([cx - badge_r, cy - badge_r, cx + badge_r, cy + badge_r],
                 fill=(16, 185, 129), outline=(255, 255, 255), width=max(3, int(size * 0.011)))
    lw = max(4, int(size * 0.020))
    draw.line([(cx - badge_r * 0.42, cy + badge_r * 0.02),
               (cx - badge_r * 0.08, cy + badge_r * 0.36),
               (cx + badge_r * 0.46, cy - badge_r * 0.34)],
              fill=(255, 255, 255), width=lw, joint="curve")

    if rounded_ratio:
        mask = rounded_mask(size, int(size * rounded_ratio))
        alpha = Image.new("RGBA", (size, size), (0, 0, 0, 0))
        alpha.paste(canvas, (0, 0), mask)
        canvas = alpha
    canvas.save(path, "PNG", optimize=True)
    print("wrote", path, canvas.size)


build(1024, 0.0, 0.22, os.path.join(OUT, "icon-1024.png"))
build(512, 0.0, 0.22, os.path.join(OUT, "icon-512.png"))
build(192, 0.0, 0.22, os.path.join(OUT, "icon-192.png"))
build(180, 0.0, 0.22, os.path.join(OUT, "apple-touch-icon.png"))
# maskable：内容留出 20% 安全区，背景满铺
build(512, 0.35, 0.0, os.path.join(OUT, "icon-maskable-512.png"))
