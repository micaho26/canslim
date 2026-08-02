#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
生成 CANSLIM 分析报表 v2（openpyxl）——调用 canslim_cn.collect() 拿实时数据。
  Sheet1「① 指标说明」= 每字母含义/指标/计算/阈值/数据源/辅助点（v2）
  Sheet2「② 个股打分表」= 分组表头 + 实时数据行
用法: python3 build_canslim_report.py 688017 300124 002472 601689
"""
import sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from canslim_cn import collect

THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
TITLE_F = Font(bold=True, size=14, color="1F2937")
GH_F = Font(bold=True, size=10, color="FFFFFF")
H_F = Font(bold=True, size=10, color="1F2937")
CELL_F = Font(size=10, color="1F2937")

GROUP_FILL = {"基础": "6B7280", "S·供给结构": "2F6DB0", "M·大盘[全局]": "6D5AA8",
              "C·当季": "2E8B57", "C辅助·现金流": "4FA97B", "A·年度": "2A9D8F",
              "S·需求": "2F6DB0", "L·相对强度": "D08A34", "I·机构": "B05A5A", "综合": "C79A2E"}
LETTER_FILL = {"M": "E7E0F0", "C": "DDF0E0", "A": "D9EFEC", "S": "DBE9F4",
               "L": "FBE6D4", "I": "F5DEDE", "N": "ECECEC"}

def fill(h): return PatternFill("solid", fgColor=h)

# ============ Sheet1 指标说明 ============
def build_desc(ws):
    ws.sheet_view.showGridLines = False
    ws["A1"] = "CANSLIM 指标说明 · 费曼校准版 v2（配套 canslim_cn.py）"; ws["A1"].font = TITLE_F
    ws.merge_cells("A1:F1")
    ws["A2"] = "总纲：M决定开不开火 · C/A决定值不值得 · N/L/S决定时机 · I确认有没有大买家 · 买点纪律决定下不下手"
    ws["A2"].font = Font(italic=True, size=10, color="6B7280"); ws.merge_cells("A2:F2")
    heads = ["字母 / 含义", "指标", "计算方法 / 口径", "判绿阈值", "数据源", "辅助观察点（费曼校准）"]
    for j, h in enumerate(heads):
        c = ws.cell(4, j + 1, h); c.font = GH_F; c.fill = fill("374151"); c.alignment = WRAP; c.border = BORDER
    data = [
        ("M", "大盘方向·总开关。约3/4股票跟随大盘，M红灯个股再好也不买；顺序上M先看。", [
            ("M闸门 + 近25日派发日", "沪深300 vs MA50/MA200；派发日=指数收跌≥0.2%且量>前日", "300在双均线上=进攻；派发日累计≥3~5=顶部预警", "新浪日K(sh000300)",
             "跟随日=反弹第4~7天涨≥1.25%且放量→绿灯(暂人工)")]),
        ("C", "当季盈利·判断“现在还灵不灵”。", [
            ("扣非净利同比 + 绝对值", "最近一期“扣非净利同比%”；并列 营收/扣非净利/归母净利(绝对亿)", "扣非同比≥25%（越大越好）", "东财 KCFJCXSYJLRTZ 等",
             "①近4季趋势：加速=好，减速=警告  ②营收同比：验证增长来自营收"),
            ("每股现金流/EPS（C辅助·不计达标）", "年报“每股经营现金流 ÷ 每股收益”", "≥1.2倍（溢价≥20%）", "东财 MGJYXJJE÷EPSJB",
             "与扣非同比互补：扣非管“长得快”，CFPS管“赚得真”。背离(利润高增但CFPS负溢价)＝危险")]),
        ("A", "年度成长·判断“过去够不够硬”。与C搭档：A防没底子，C防已见顶。", [
            ("归母净利同比 + ROE + 绝对值", "最近年报“归母净利同比%”“加权ROE%”；并列 归母净利(绝对亿)", "净利≥25% 且 ROE≥15%", "东财 PARENTNETPROFITTZ+ROEJQ",
             "①近3年净利序列(稳步递升 vs 困境反转：负→小→大＝反转型，A弱需C补)  ②类型标注")]),
        ("S", "供需·供给少 + 需求强。供给是结构，需求看成交量。", [
            ("量能比（需求·主指标）", "近20日均量 ÷ 前60日均量", "≥1.2", "新浪日K",
             "机构强度：1.2~1.5温和 / 1.5~2.5明显放量(常有机构) / >2.5剧烈"),
            ("市值·股本（供给·展示）", "总/流通市值、总/流通股本 + 盘型", "偏好中小盘弹性", "腾讯行情",
             "超大盘>1000 / 大盘300~1000 / 中盘100~300 / 小盘30~100 / 微盘<30亿"),
            ("吸筹/派发（需求质量）", "近10日：吸筹=量≥1.5×均量+收上1/3+涨；派发=量≥1.5×+收下1/3+跌", "进多于出为佳", "新浪日K",
             "巨量收高=吸筹，收低=派发。增发/回购/拆分事件人工核 cninfo/东财F10股本结构")]),
        ("L", "龙头vs落后·买领军避落后。", [
            ("6月超额（RS） + RS线新高", "个股近126日涨幅 − 沪深300涨幅；RS线=个股/300比值是否近120日高点", "超额≥20%", "新浪日K",
             "RS线创新高＝领先确认(常在价格突破前先新高)；调整市抗跌倍数≤1.5领军/≥2.5落后(暂人工)")]),
        ("I", "机构认同·谁在买。要early sponsorship，别买被买满的。", [
            ("基金数·ETF占比·机构持股%·股东户数环比", "东财F10股东研究(季度)：持股基金只数、ETF被动占比、机构合计持流通比、股东户数环比", "户数降=筹码集中(好)；基金数环比增", "东财 F10 ShareholderResearch",
             "ETF被动占比高+户数暴增＝散户追高(质量弱)；“明星主动基金”含金量仍需人工查天天基金/晨星")]),
        ("N", "新驱动·已移出自动打分。质化，读新闻/产业研究。", [
            ("新技术/产品/市场/供应商", "追踪新闻、财报、JD、招标信号（质化）", "—", "tech-intel 技能 / 产业研究",
             "另立课题；买点(放量突破合格底部枢轴+5%以内、-7~8%止损)作人工纪律")]),
    ]
    r = 5
    for letter, meaning, items in data:
        start = r
        for ind, calc, thr, src, aux in items:
            ws.cell(r, 2, ind).font = H_F
            for col, val in zip((3, 4, 5, 6), (calc, thr, src, aux)):
                ws.cell(r, col, val).font = CELL_F
            for j in range(1, 7):
                cc = ws.cell(r, j); cc.border = BORDER; cc.alignment = LEFT if j in (3, 5, 6) else WRAP
            r += 1
        ws.merge_cells(start_row=start, start_column=1, end_row=r - 1, end_column=1)
        top = ws.cell(start, 1, f"{letter}\n\n{meaning}")
        top.font = Font(bold=True, size=11, color="1F2937")
        top.alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)
        for rr in range(start, r):
            ws.cell(rr, 1).fill = fill(LETTER_FILL.get(letter, "FFFFFF"))
    note = ("注：达标 X/4 只算 C·A·S·L 四项主指标（N已移出、M为闸门、CFPS/I/趋势为辅助不计达标），不做加权总分。"
            "脚本为粗筛体检卡，买点/底部形态/龙头质量/明星基金含金量仍需人工按框架判断。")
    ws.cell(r + 1, 1, note).font = Font(size=9, italic=True, color="9CA3AF")
    ws.merge_cells(start_row=r + 1, start_column=1, end_row=r + 1, end_column=6)
    for j, w in enumerate([22, 26, 40, 18, 24, 46]):
        ws.column_dimensions[get_column_letter(j + 1)].width = w
    ws.row_dimensions[1].height = 22

# ============ Sheet2 打分表 ============
# (分组, 列名, 数据key)  —— key 为 None 表示 M 全局列
COLS = [
    ("基础", "代码", "code"), ("基础", "名称", "name"), ("基础", "分析日期", "date"),
    ("基础", "现价", "price"), ("基础", "PE", "pe"), ("基础", "PB", "pb"),
    ("S·供给结构", "总市值(亿)", "total_cap"), ("S·供给结构", "盘型", "band"),
    ("S·供给结构", "流通市值(亿)", "circ_cap"), ("S·供给结构", "总股本(亿股)", "total_share"),
    ("S·供给结构", "流通股本(亿股)", "circ_share"),
    ("M·大盘[全局]", "M闸门", "__gate__"), ("M·大盘[全局]", "近25日派发日", "__dist__"),
    ("C·当季", "营收(亿)", "rev"), ("C·当季", "营收同比%", "rev_tz"), ("C·当季", "扣非净利(亿)", "kcf"),
    ("C·当季", "扣非同比%", "kcf_tz"), ("C·当季", "状态", "c_state"), ("C·当季", "近4季趋势", "c_trend"),
    ("C·当季", "归母净利(亿)", "pnp"), ("C·当季", "归母同比%", "pnp_tz"),
    ("C辅助·现金流", "每股现金流", "cfps"), ("C辅助·现金流", "EPS", "eps"),
    ("C辅助·现金流", "溢价%", "cfps_prem"), ("C辅助·现金流", "状态", "cfps_state"),
    ("A·年度", "归母净利(亿)", "a_pnp"), ("A·年度", "归母同比%", "a_tz"), ("A·年度", "ROE%", "roe"),
    ("A·年度", "状态", "a_state"), ("A·年度", "近3年序列", "a_seq"), ("A·年度", "类型", "a_type"),
    ("S·需求", "量能比", "vol_ratio"), ("S·需求", "状态", "s_state"), ("S·需求", "近10日吸/派", "acc_dist"),
    ("L·相对强度", "6月超额%", "rs"), ("L·相对强度", "状态", "l_state"),
    ("L·相对强度", "RS线新高?", "rs_nh"), ("L·相对强度", "距52周高%", "off_high"),
    ("I·机构", "基金数", "fund_n"), ("I·机构", "ETF占比%", "etf_ratio"), ("I·机构", "机构持股%", "org_ratio"),
    ("I·机构", "户数环比%", "holder_chg"), ("I·机构", "评估", "i_state"),
    ("综合", "达标C·A·S·L", "hit"), ("综合", "机读结论", "verdict"), ("综合", "人工结论/信号", "signal"),
]

def build_score(ws, mkt, data):
    ws.sheet_view.showGridLines = False
    groups, j = [], 1
    while j <= len(COLS):
        g, k = COLS[j - 1][0], j
        while k <= len(COLS) and COLS[k - 1][0] == g:
            k += 1
        groups.append((g, j, k - 1)); j = k
    for g, c1, c2 in groups:
        ws.merge_cells(start_row=1, start_column=c1, end_row=1, end_column=c2)
        for c in range(c1, c2 + 1):
            cc = ws.cell(1, c); cc.fill = fill(GROUP_FILL[g]); cc.border = BORDER
        cc = ws.cell(1, c1, g); cc.font = GH_F; cc.alignment = WRAP
    for j, (g, name, key) in enumerate(COLS, 1):
        c = ws.cell(2, j, name); c.font = H_F; c.fill = fill("EEF1F5"); c.alignment = WRAP; c.border = BORDER
    for i, d in enumerate(data, start=3):
        for j, (g, name, key) in enumerate(COLS, 1):
            if key == "__gate__":
                val = mkt["gate"]
            elif key == "__dist__":
                val = mkt["dist"]
            else:
                val = d.get(key, "—")
            if val is None:
                val = "—"
            c = ws.cell(i, j, val); c.font = CELL_F; c.border = BORDER
            c.alignment = LEFT if name in ("机读结论", "人工结论/信号", "近4季趋势", "近3年序列", "M闸门", "评估", "类型") else WRAP
    ws.freeze_panes = "C3"
    wmap = {"代码": 9, "名称": 11, "分析日期": 11, "机读结论": 30, "人工结论/信号": 24, "M闸门": 18,
            "近4季趋势": 20, "近3年序列": 14, "近10日吸/派": 11, "评估": 16, "类型": 9,
            "达标C·A·S·L": 11, "状态": 9, "近25日派发日": 8}
    for j, (g, name, key) in enumerate(COLS, 1):
        ws.column_dimensions[get_column_letter(j)].width = wmap.get(name, 8.6)
    ws.row_dimensions[1].height = 18; ws.row_dimensions[2].height = 30

if __name__ == "__main__":
    raw, fast, out_name, codes, i = sys.argv[1:], "--fast" in sys.argv, None, [], 0
    while i < len(raw):
        a = raw[i]
        if a == "--fast": i += 1
        elif a == "--out": out_name = raw[i + 1] if i + 1 < len(raw) else None; i += 2
        else: codes.append(a); i += 1
    codes = codes or ["688017", "300124", "002472", "601689"]
    print(f"取数中... {len(codes)}只{' [fast:跳过机构]' if fast else ''}")
    mkt, data = collect(codes, fast=fast)
    wb = Workbook()
    build_desc(wb.active); wb.active.title = "① 指标说明"
    build_score(wb.create_sheet("② 个股打分表"), mkt, data)
    out = f"CANSLIM-{out_name}.xlsx" if out_name else "CANSLIM-分析报表.xlsx"
    wb.save(out)
    print("已生成:", out, "| 大盘:", mkt["gate"], "派发日", mkt["dist"], "| 股票", len(data), "只")
