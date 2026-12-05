# -*- coding: utf-8 -*-
"""把 www 打包成单文件 HTML（可直接用手机浏览器打开，或交给任意 APK 壳）。"""
import os
import re

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
WWW = os.path.join(ROOT, "www")
DIST = os.path.join(ROOT, "dist")
os.makedirs(DIST, exist_ok=True)


def read(path):
    with open(path, "r", encoding="utf-8") as fh:
        return fh.read()


html = read(os.path.join(WWW, "index.html"))

css = read(os.path.join(WWW, "css", "app.css"))
html = html.replace(
    '<link rel="stylesheet" href="css/app.css">',
    "<style>\n" + css + "\n  </style>"
)
# 单文件版不需要 manifest / 图标外链
html = re.sub(r'\s*<link rel="manifest"[^>]*>', "", html)
html = re.sub(r'\s*<link rel="icon"[^>]*>', "", html)
html = re.sub(r'\s*<link rel="apple-touch-icon"[^>]*>', "", html)

scripts = ["zip.js", "xlsx.js", "docx.js", "data.js", "app.js"]
for name in scripts:
    code = read(os.path.join(WWW, "js", name))
    tag = '<script src="js/%s"></script>' % name
    if tag not in html:
        raise SystemExit("未找到脚本标签： " + tag)
    if "</script" in code.lower():
        raise SystemExit("脚本中包含 </script>，需要转义：" + name)
    html = html.replace(tag, "<script>\n" + code + "\n  </script>")

html = html.replace(
    "<title>校平台助手 · 综合素质评价材料生成</title>",
    "<title>校平台助手 · 综合素质评价材料生成（单文件版）</title>\n  <!-- 单文件离线版：无需网络与服务器 -->"
)

out = os.path.join(DIST, "校平台助手-单文件版.html")
with open(out, "w", encoding="utf-8") as fh:
    fh.write(html)
print("wrote", out, len(html.encode("utf-8")), "bytes")
