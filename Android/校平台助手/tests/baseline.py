# -*- coding: utf-8 -*-
"""生成 Python 参考基线：处理样例 Excel，输出 JSON 供 JS 端对比。"""
import json
import os
import re
import sys

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
FIXTURES = os.path.join(HERE, "fixtures")

GAO_YI = [
    "高一", "高一、高二", "三个年段",
    "所有学生（本月有值周的班级填写，未轮到的班级等后续再补充）（一学期填写一次）",
    "所有学生（学生自行提供家务劳动照片，3月份已经填写的，不用再填写）（一学期填写一次）",
    "所有学生", "所有团员学生", "主题班会根据各班开展的情况填写", "学生提供自己做家务照片",
    "照片班主任自行提供", "如有参加志愿者服务活动，可以填写",
    "如有参加中草药种植基地劳动，可以填写",
]
GAO_ER = [
    "高二", "高一、高二", "三个年段",
    "所有学生（本月有值周的班级填写，未轮到的班级等后续再补充）（一学期填写一次）",
    "所有学生（学生自行提供家务劳动照片，3月份已经填写的，不用再填写）（一学期填写一次）",
    "照片班主任自行提供", "所有学生", "所有团员学生", "主题班会根据各班开展的情况填写",
    "学生提供自己做家务照片", "如有参加志愿者服务活动，可以填写",
    "如有参加中草药种植基地劳动，可以填写",
]
GAO_SAN = [
    "高三", "三个年段",
    "所有学生（本月有值周的班级填写，未轮到的班级等后续再补充）（一学期填写一次）",
    "所有学生（学生自行提供家务劳动照片，3月份已经填写的，不用再填写）（一学期填写一次）",
    "所有学生", "所有团员学生", "主题班会根据各班开展的情况填写", "学生提供自己做家务照片",
    "照片班主任自行提供", "如有参加志愿者服务活动，可以填写",
    "如有参加中草药种植基地劳动，可以填写",
]
PATTERNS = {
    "高一": "高一|高一、高二|高一、高三|所有学生|所有团员学生|三个年段|主题班会|学生提供自己做家务照片|如有参加志愿者服务活动，可以填写|如有参加中草药种植基地劳动，可以填写|照片班主任自行提供",
    "高二": "高二|高一、高二|所有学生|所有团员学生|三个年段|主题班会|学生提供自己做家务照片|如有参加志愿者服务活动，可以填写|如有参加中草药种植基地劳动，可以填写|照片班主任自行提供",
    "高三": "高三|所有学生|所有团员学生|三个年段|主题班会|学生提供自己做家务照片|如有参加志愿者服务活动，可以填写|如有参加中草药种植基地劳动，可以填写|照片班主任自行提供",
}
EXACT = {"高一": GAO_YI, "高二": GAO_ER, "高三": GAO_SAN}
HEADERS = ["序号", "活动起止", "维度", "活动项目", "承担角色", "活动课程名称",
           "填写年段", "活动地点", "次数", "活动课时/小时"]
LABOR_MAP = {
    "实践项目：日常生活劳动": "日常生活劳动",
    "实践项目：服务性劳动": "服务性劳动",
    "实践项目：生产劳动": "生产劳动",
}
STAT_KEYS = [
    ("主题班会", "主题班会"),
    ("集体活动", "集体活动"),
    ("实践项目：日常生活劳动", "日常生活劳动"),
    ("爱党爱国教育", "爱党爱国教育"),
    ("党团活动", "党团活动"),
    ("实践项目：服务性劳动", "服务性劳动"),
    ("实践项目：生产劳动", "生产劳动"),
]


def cell_text(value):
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def load(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active
    rows = [[cell_text(c) for c in row] for row in ws.iter_rows(values_only=True)]
    # 拆开竖向合并单元格，向下填充
    for rng in list(ws.merged_cells.ranges):
        min_col, min_row, max_col, max_row = rng.bounds
        if min_col == max_col and max_row > min_row:
            value = rows[min_row - 1][min_col - 1] if rows else ""
            for r in range(min_row - 1, max_row):
                if rows[r][min_col - 1] == "":
                    rows[r][min_col - 1] = value
    return rows


def find_header(rows):
    best = None
    for idx, row in enumerate(rows[:20]):
        hits = sum(1 for name in HEADERS if name in row)
        if hits >= 4 and (best is None or hits > best[1]):
            best = (idx, hits)
    return best[0] if best else None


def build(rows):
    hi = find_header(rows)
    header = rows[hi]
    data = []
    for row in rows[hi + 1:]:
        rec = {}
        for i, name in enumerate(header):
            if name:
                rec[name] = row[i] if i < len(row) else ""
        if not (rec.get("活动项目") or rec.get("活动课程名称")):
            continue
        if "注意" in rec.get("活动起止", ""):
            continue
        data.append(rec)
    return data, header


def to_number(text):
    try:
        return float(text)
    except (TypeError, ValueError):
        return 0.0


def process(path, grade):
    rows = load(path)
    data, header = build(rows)
    pattern = re.compile(PATTERNS[grade])
    exact = set(EXACT[grade])
    items = []
    exact_count = 0
    for rec in data:
        year = rec.get("填写年段", "")
        activity = rec.get("活动课程名称", "")
        project = rec.get("活动项目", "")
        if project in LABOR_MAP:
            activity = LABOR_MAP[project]
        if not pattern.search(year):
            continue
        if year in exact:
            exact_count += 1
        items.append({
            "time": rec.get("活动起止", ""),
            "project": project,
            "activity": activity.replace("\n", " "),
            "year": year,
            "hours": to_number(rec.get("活动课时/小时", "")),
        })
    stats = []
    total = 0.0
    for kw, label in STAT_KEYS:
        value = sum(it["hours"] for it in items if kw in it["project"])
        total += value
        stats.append([label, round(value, 2)])
    return {
        "file": os.path.basename(path),
        "grade": grade,
        "headers": header,
        "count": len(items),
        "exactCount": exact_count,
        "items": items,
        "stats": stats,
        "total": round(total, 2),
    }


def main():
    files = sys.argv[1:] or sorted(
        os.path.join(FIXTURES, name) for name in os.listdir(FIXTURES)
        if name.endswith(".xlsx") and not name.startswith("sample-materials")
    )
    out = {}
    for path in files:
        for grade in ("高一", "高二", "高三"):
            key = f"{os.path.basename(path)}::{grade}"
            out[key] = process(path, grade)
    json_path = os.path.join(HERE, "fixtures", "baseline.json")
    with open(json_path, "w", encoding="utf-8") as fh:
        json.dump(out, fh, ensure_ascii=False, indent=2)
    print("wrote", json_path)
    for key, value in out.items():
        print(key, "count", value["count"], "exact", value["exactCount"],
              "stats", value["stats"])


if __name__ == "__main__":
    main()
