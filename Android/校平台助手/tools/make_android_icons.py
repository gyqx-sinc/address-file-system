# -*- coding: utf-8 -*-
"""从 www/icons/icon-1024.png 生成 Android 启动图标（各 dpi）。"""
import os

from PIL import Image

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
SOURCE = os.path.join(ROOT, "www", "icons", "icon-1024.png")
RES = os.path.join(ROOT, "android", "app", "src", "main", "res")

SIZES = {
    "mipmap-mdpi": 48,
    "mipmap-hdpi": 72,
    "mipmap-xhdpi": 96,
    "mipmap-xxhdpi": 144,
    "mipmap-xxxhdpi": 192,
}

image = Image.open(SOURCE).convert("RGBA")
for folder, size in SIZES.items():
    target_dir = os.path.join(RES, folder)
    os.makedirs(target_dir, exist_ok=True)
    icon = image.resize((size, size), Image.LANCZOS)
    path = os.path.join(target_dir, "ic_launcher.png")
    icon.save(path, "PNG", optimize=True)
    print("wrote", path, icon.size)
