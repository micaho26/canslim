#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""具身机器人产业链 CANSLIM 快筛：按类别跑全部标的(fast,先看C·A·S·L)，汇总一张Excel。"""
from collections import OrderedDict
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font
from canslim_cn import collect
from build_canslim_report import build_desc, fill, GH_F, CELL_F, BORDER, WRAP, LEFT

CATS = OrderedDict([
    ("①算力", ["688256", "688041", "688343"]),
    ("②传感器", ["688322", "603662", "300007", "688582"]),
    ("③减速器", ["688017", "002472", "002896", "603915", "300258"]),
    ("④电机伺服", ["300124", "603728", "688160", "688320", "300660", "300503"]),
    ("⑤丝杠", ["601689", "300580", "603667", "601100", "603009", "300953", "300100"]),
    ("⑥灵巧手", ["003021", "688279"]),
    ("⑦本体总成", ["002050", "002747", "688165", "002527"]),
    ("⑧材料", ["300115", "688716", "301076"]),
])
cat_of = OrderedDict()
for cat, cs in CATS.items():
    for c in cs:
        cat_of.setdefault(c, cat)
codes = list(cat_of.keys())

mkt, data = collect(codes, fast=True)

COLS = [
    ("类别", None), ("代码", "code"), ("名称", "name"), ("达标", "hit"),
    ("C", "c_state"), ("A", "a_state"), ("S", "s_state"), ("L", "l_state"),
    ("扣非同比%", "kcf_tz"), ("营收同比%", "rev_tz"), ("C趋势", "c_trend"),
    ("归母同比%(年)", "a_tz"), ("ROE%", "roe"), ("A类型", "a_type"),
    ("量能比", "vol_ratio"), ("6月超额%", "rs"), ("RS新高", "rs_nh"),
    ("现价", "price"), ("PE", "pe"), ("总市值(亿)", "total_cap"), ("盘型", "band"),
    ("机读结论", "verdict"),
]

def hitnum(d):
    try:
        return int(str(d.get("hit", "0/4")).split("/")[0])
    except Exception:
        return -1

catorder = {c: i for i, c in enumerate(CATS)}
rows = sorted(data, key=lambda d: (catorder.get(cat_of.get(d["code"]), 99), -hitnum(d)))

wb = Workbook()
build_desc(wb.active); wb.active.title = "① 指标说明"
ws = wb.create_sheet("② 机器人链CASL汇总")
ws.sheet_view.showGridLines = False
ws.cell(1, 1, f"具身机器人产业链 · CANSLIM快筛(fast,先看C·A·S·L) · 大盘{mkt['gate']} 近25日派发日{mkt['dist']}").font = Font(bold=True, size=12, color="1F2937")
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(COLS))
for j, (name, key) in enumerate(COLS, 1):
    c = ws.cell(2, j, name); c.font = GH_F; c.fill = fill("374151"); c.alignment = WRAP; c.border = BORDER
for i, d in enumerate(rows, 3):
    for j, (name, key) in enumerate(COLS, 1):
        val = cat_of.get(d["code"]) if key is None else d.get(key, "—")
        if val is None:
            val = "—"
        c = ws.cell(i, j, val); c.font = CELL_F; c.border = BORDER
        c.alignment = LEFT if name in ("机读结论", "C趋势", "名称", "类别", "A类型") else WRAP
ws.freeze_panes = "D3"
wmap = {"名称": 11, "机读结论": 30, "C趋势": 18, "类别": 10, "达标": 7, "A类型": 8, "RS新高": 8, "盘型": 7}
for j, (name, key) in enumerate(COLS, 1):
    ws.column_dimensions[get_column_letter(j)].width = wmap.get(name, 8.5)
ws.row_dimensions[2].height = 28
out = "CANSLIM-机器人链快筛.xlsx"
wb.save(out)

print("已生成", out, "| 共", len(rows), "只 | 大盘", mkt["gate"], "派发日", mkt["dist"])
print("\n达标≥2/4 的苗子：")
for d in rows:
    if hitnum(d) >= 2:
        print(f"  {cat_of.get(d['code'])} {d['name']}({d['code']}) {d['hit']} {d['verdict']}")
print("\n全部（按类别）：")
for d in rows:
    print(f"  {cat_of.get(d['code']):<8}{d.get('name','?'):<8}{d['code']} 达标{d.get('hit','—')} C{d.get('c_state','—')} A{d.get('a_state','—')} S{d.get('s_state','—')} L{d.get('l_state','—')}")
