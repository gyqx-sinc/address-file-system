# -*- coding: utf-8 -*-
"""用 openpyxl / python-docx 校验 App 生成的文件，确认 Office 可正常打开。"""
import os
import zipfile

import openpyxl
from docx import Document

HERE = os.path.dirname(os.path.abspath(__file__))
FIX = os.path.join(HERE, "fixtures")

xlsx_path = os.path.join(FIX, "out-materials.xlsx")
wb = openpyxl.load_workbook(xlsx_path)
ws = wb.active
print("[xlsx] sheet:", ws.title, "dims:", ws.dimensions, "freeze:", ws.freeze_panes)
for row in ws.iter_rows(min_row=1, max_row=4, values_only=True):
    print("   ", row)
print("[xlsx] rows:", ws.max_row, "cols:", ws.max_column, "merged:", list(ws.merged_cells.ranges))
assert ws.cell(row=1, column=1).value == "序号"
assert ws.cell(row=2, column=4).value, "activities 列内容为空"

docx_path = os.path.join(FIX, "out-doc-0.docx")
doc = Document(docx_path)
print("[docx] paragraphs:", len(doc.paragraphs))
for p in doc.paragraphs:
    print("   ", repr(p.text[:60]))
text = "\n".join(p.text for p in doc.paragraphs)
assert text.startswith("时间：") and "感悟：" in text
assert "&" in text and "<" in text

zip_path = os.path.join(FIX, "out-docs.zip")
with zipfile.ZipFile(zip_path) as zf:
    bad = zf.testzip()
    assert bad is None, bad
    print("[zip] entries:", zf.namelist())
    with zf.open(zf.namelist()[0]) as fh:
        inner = Document(fh)
        print("[zip] inner docx paragraphs:", len(inner.paragraphs))

print("\nALL OUTPUTS VALID")
