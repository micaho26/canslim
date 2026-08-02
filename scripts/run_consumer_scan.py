#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
消费行业 CANSLIM 全量快筛 —— 全市场枚举 → 预筛淘汰 → C·A·S·L 打分 → 分层出表。

三段式，跑完得到"重点池 / 候选 / 观察 / 淘汰"四层，直接照重点池去看财报。
  ① 全市场枚举：东财 clist 拉全A股，按细分行业(f100)归入 11 个消费大类
  ② 预筛淘汰：剔 ST/退市/次新，市值 < --min-cap 亿的剔掉（默认 50 亿）
  ③ CANSLIM：对幸存者跑 canslim_cn.score()（默认 fast，跳过机构接口防限流）
     + 并挂 H1 业绩预告（东财 RPT_PUBLIC_OP_NEWPREDICT）——半年报 8 月才出，
       预告是当下唯一能看到的"二季度"信号

用法:
  python3 run_consumer_scan.py --list-only              # 只看有多少只、怎么分类，不取财务
  python3 run_consumer_scan.py                          # 默认：市值≥50亿全跑
  python3 run_consumer_scan.py --min-cap 100            # 只跑市值≥100亿（更快）
  python3 run_consumer_scan.py --bucket 白酒 饮料乳品     # 只跑指定大类
  python3 run_consumer_scan.py --full                   # 不设市值门槛（最慢）
断点续跑：结果缓存在 .cache/consumer_<日期>.json，中断后重跑自动跳过已完成的票。
"""
import json, os, subprocess, sys, time
from collections import OrderedDict, Counter
from datetime import datetime

from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, Alignment

from canslim_cn import kline_full, market_gate, distribution_days, score
from build_canslim_report import build_desc, fill, GH_F, CELL_F, BORDER, WRAP, LEFT

HERE = os.path.dirname(os.path.abspath(__file__))
CACHE_DIR = os.path.join(HERE, ".cache")

# ---------------- 消费行业大类映射（键=东财细分行业 f100，申万二级口径）----------------
BUCKETS = OrderedDict([
    ("①白酒",      ["白酒Ⅱ", "白酒"]),
    ("②啤酒饮料乳品", ["非白酒", "饮料乳品", "啤酒", "软饮料", "乳品", "其他酒类"]),
    ("③食品零食",   ["休闲食品", "食品加工", "农产品加工", "预加工食品", "零食", "烘焙食品",
                   "熟食", "保健品", "其他食品"]),
    ("④调味品",     ["调味发酵品Ⅱ", "调味发酵品"]),
    ("⑤家电",      ["白色家电", "白色家电Ⅱ", "黑色家电", "小家电", "厨卫电器",
                   "其他家电Ⅱ", "家电零部件Ⅱ", "照明设备Ⅱ"]),
    ("⑥家居轻工",   ["家居用品", "文娱用品", "包装印刷", "造纸"]),
    ("⑦美护医美",   ["化妆品", "个护用品", "医疗美容"]),
    ("⑧服饰珠宝",   ["服装家纺", "饰品", "纺织制造", "鞋帽及其他"]),
    ("⑨零售电商",   ["一般零售", "专业连锁Ⅱ", "互联网电商", "旅游零售Ⅱ", "贸易Ⅱ", "商业物业经营"]),
    ("⑩餐旅服务",   ["酒店餐饮", "旅游及景区", "教育", "体育Ⅱ", "本地生活服务Ⅱ"]),
    ("⑪宠物农牧",   ["饲料", "养殖业", "动物保健Ⅱ", "种植业", "宠物食品", "渔业", "林业Ⅱ"]),
])
IND2BUCKET = {ind: b for b, inds in BUCKETS.items() for ind in inds}
# --brand：只看品牌消费。申万把造纸/包装/纺纱/养殖也算轻工-消费，但那是B2B或强周期，
# 跟"品牌护城河"不是一回事，这些行业在 --brand 下剔除。
B2B_CYCLE_INDS = {"包装印刷", "造纸", "纺织制造", "饲料", "养殖业", "种植业",
                  "动物保健Ⅱ", "渔业", "林业Ⅱ", "贸易Ⅱ", "农产品加工"}
# 出现这些字样但没归类的行业，跑完提示一下，方便加进 BUCKETS
HINT_KW = ["食品", "饮料", "酒", "家电", "家居", "服装", "纺织", "零售", "商业", "旅游",
           "酒店", "餐饮", "化妆", "个护", "美容", "珠宝", "饰品", "宠物", "养殖", "乳"]


def _curl_json(url, referer="https://quote.eastmoney.com/", tries=5):
    for k in range(tries):
        try:
            r = subprocess.run(["curl", "-s", "-m", "15", "-H", "User-Agent: Mozilla/5.0",
                                "-H", f"Referer: {referer}", url], capture_output=True, timeout=20)
            txt = r.stdout.decode("utf-8", "replace").strip()
            if txt:
                return json.loads(txt)
        except Exception:
            pass
        time.sleep(1.0 + k)          # 限流退避
    return None


# push2 主域名限流很凶，push2delay(延迟行情)更稳；筛选只用市值/行业/名称，延迟无影响
PUSH_HOSTS = ["push2delay.eastmoney.com", "push2.eastmoney.com"]


def _clist(path_qs, tries=3):
    """按 host 轮换取 clist，全失败返回 None。"""
    for k in range(tries):
        for h in PUSH_HOSTS:
            j = _curl_json(f"https://{h}/api/qt/clist/get?{path_qs}", tries=1)
            if ((j or {}).get("data") or {}).get("diff"):
                return j
        time.sleep(1.5 + 2 * k)
    return None


# ---------------- ① 全市场枚举 ----------------
def fetch_universe():
    """拉全A股：代码/名称/现价/涨幅/PE/总市值(元)/细分行业。"""
    rows, pn = [], 1
    while True:
        j = _clist(f"pn={pn}&pz=100&po=1&np=1&fltt=2&invt=2&fid=f12"
                   "&fs=m:0+t:6,m:0+t:80,m:1+t:2,m:1+t:23"
                   "&fields=f12,f14,f2,f3,f9,f20,f100")
        d = ((j or {}).get("data") or {}).get("diff") or []
        if not d:
            break
        rows += d
        total = (j["data"] or {}).get("total") or 0
        sys.stdout.write(f"\r  枚举全A股 {len(rows)}/{total} ...")
        sys.stdout.flush()
        if len(d) < 100 or (total and len(rows) >= total):
            break
        pn += 1
        time.sleep(0.5)
    print()
    return rows


def num(x):
    return x if isinstance(x, (int, float)) else None


def classify(rows, min_cap, buckets_want=None, brand_only=False):
    """归类 + 预筛。返回 (keep, dropped, unmatched_hint)"""
    keep, dropped, unmatched = [], [], Counter()
    for r in rows:
        ind = r.get("f100") or "-"
        bkt = IND2BUCKET.get(ind)
        if not bkt:
            if any(k in ind for k in HINT_KW):
                unmatched[ind] += 1
            continue
        if brand_only and ind in B2B_CYCLE_INDS:
            continue
        if buckets_want and not any(w in bkt for w in buckets_want):
            continue
        code, name = r.get("f12"), r.get("f14") or ""
        cap = num(r.get("f20"))
        cap_yi = round(cap / 1e8, 1) if cap else None
        item = {"code": code, "name": name, "bucket": bkt, "ind": ind,
                "cap_yi": cap_yi, "pe0": num(r.get("f9")), "chg": num(r.get("f3"))}
        if any(t in name for t in ("ST", "退")):
            item["drop"] = "ST/退市"
        elif cap_yi is None:
            item["drop"] = "无市值(停牌?)"
        elif cap_yi < min_cap:
            item["drop"] = f"市值{cap_yi}亿<{min_cap}亿"
        if item.get("drop"):
            dropped.append(item)
        else:
            keep.append(item)
    order = {b: i for i, b in enumerate(BUCKETS)}
    keep.sort(key=lambda x: (order.get(x["bucket"], 99), -(x["cap_yi"] or 0)))
    dropped.sort(key=lambda x: (order.get(x["bucket"], 99), -(x["cap_yi"] or 0)))
    return keep, dropped, unmatched


# ---------------- ② H1 业绩预告 ----------------
def fetch_forecast(period="2026-06-30"):
    """东财业绩预告 → {code: {...}}。半年报未出时的"二季度"替代信号。
    同一只票会有多条：004=归母 / 005=扣非 / 003=EPS / 006=营收。
    CANSLIM 的 C 看扣非，所以扣非、归母都留，并算两者差(非经常性损益贡献)。"""
    out, pn = {}, 1
    while True:
        j = _curl_json("https://datacenter-web.eastmoney.com/api/data/v1/get?"
                       "reportName=RPT_PUBLIC_OP_NEWPREDICT"
                       "&columns=SECURITY_CODE,SECURITY_NAME_ABBR,REPORT_DATE,PREDICT_FINANCE_CODE,"
                       "PREDICT_TYPE,INCREASE_JZ,FORECAST_JZ,PREDICT_CONTENT"
                       f"&filter=(REPORT_DATE%3D%27{period}%27)&pageNumber={pn}&pageSize=500"
                       "&sortColumns=SECURITY_CODE&sortTypes=1",
                       referer="https://data.eastmoney.com/")
        res = (j or {}).get("result") or {}
        data = res.get("data") or []
        if not data:
            break
        for r in data:
            c = r.get("SECURITY_CODE")
            if not c:
                continue
            rec = out.setdefault(c, {"type": None, "kcf": None, "pnp": None, "profit_yi": None})
            fin = r.get("PREDICT_FINANCE_CODE")
            inc = r.get("INCREASE_JZ")
            inc = round(inc, 1) if isinstance(inc, (int, float)) else None
            fj = r.get("FORECAST_JZ")
            if fin == "005":                       # 扣非净利
                rec["kcf"] = inc
            elif fin == "004":                     # 归母净利
                rec["pnp"] = inc
                if isinstance(fj, (int, float)):
                    rec["profit_yi"] = round(fj / 1e8, 2)
            if fin in ("004", "005") and not rec["type"]:
                rec["type"] = r.get("PREDICT_TYPE") or "—"
        sys.stdout.write(f"\r  拉 H1({period}) 业绩预告 {len(out)} 家 ...")
        sys.stdout.flush()
        if len(data) < 500:
            break
        pn += 1
        time.sleep(0.35)
    print()
    return out


def fc_main(d):
    """预告主口径：扣非优先(对齐CANSLIM的C)，缺失时退回归母。"""
    v = d.get("fc_kcf")
    return v if isinstance(v, (int, float)) else d.get("fc_pnp")


# ---------------- ③ 分层 ----------------
def hitnum(d):
    try:
        return int(str(d.get("hit", "0/4")).split("/")[0])
    except Exception:
        return -1


def tier_of(d):
    """🔥重点 / ⭐候选 / 👀观察 / ❌淘汰 + 淘汰原因"""
    h = hitnum(d)
    inc = fc_main(d)
    fc_hot = isinstance(inc, (int, float)) and inc >= 25
    fc_strong = isinstance(inc, (int, float)) and inc >= 50
    if h >= 3:
        return "🔥重点", ""
    if h == 2 and (str(d.get("c_state", "")).startswith("🟢") or fc_hot):
        return "⭐候选", ""
    if h == 2:
        return "👀观察", ""
    # Q1 弱但 H1 预告(扣非)大幅加速 = CANSLIM 的 C 正要转好，捞回来
    if h <= 1 and fc_strong and not str(d.get("l_state", "")).startswith("🔴"):
        return "⭐候选", "Q1弱但H1预告加速"
    bad = []
    for lbl, key in (("C", "c_state"), ("A", "a_state"), ("S", "s_state"), ("L", "l_state")):
        v = str(d.get(key, ""))
        if not v.startswith("🟢"):
            bad.append(lbl + v.lstrip("🟢🟡🔴⚪⏭"))
    return "❌淘汰", "·".join(bad)


# ---------------- 缓存 ----------------
def cache_path(tag):
    os.makedirs(CACHE_DIR, exist_ok=True)
    return os.path.join(CACHE_DIR, f"consumer_{tag}_{datetime.now():%Y%m%d}.json")


def load_cache(p):
    if os.path.exists(p):
        try:
            with open(p, encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return {}


def save_cache(p, obj):
    with open(p, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False)


# ---------------- Excel ----------------
COLS = [
    ("分层", "tier"), ("大类", "bucket"), ("细分行业", "ind"), ("代码", "code"), ("名称", "name"),
    ("达标", "hit"), ("C", "c_state"), ("A", "a_state"), ("S", "s_state"), ("L", "l_state"),
    ("H1预告", "fc_type"), ("H1预告扣非%", "fc_kcf"), ("H1预告归母%", "fc_pnp"),
    ("H1预告净利(亿)", "fc_profit"), ("预告含金量", "fc_quality"),
    ("报告期", "rpt"), ("扣非同比%", "kcf_tz"), ("营收同比%", "rev_tz"), ("C趋势", "c_trend"),
    ("归母同比%(年)", "a_tz"), ("ROE%", "roe"), ("A类型", "a_type"),
    ("量能比", "vol_ratio"), ("吸/派", "acc_dist"), ("6月超额%", "rs"), ("RS新高", "rs_nh"),
    ("距52周高%", "off_high"), ("现价", "price"), ("PE", "pe"), ("总市值(亿)", "total_cap"),
    ("盘型", "band"), ("机读结论", "verdict"), ("淘汰原因", "why_out"), ("人工结论", "signal"),
]
LEFT_COLS = ("机读结论", "C趋势", "名称", "大类", "细分行业", "A类型", "淘汰原因",
             "人工结论", "H1预告", "分层", "预告含金量")
WMAP = {"分层": 9, "大类": 13, "细分行业": 12, "名称": 11, "机读结论": 28, "C趋势": 18,
        "达标": 6.5, "A类型": 8, "RS新高": 8, "盘型": 7, "H1预告": 9,
        "H1预告扣非%": 11, "H1预告归母%": 11, "H1预告净利(亿)": 12, "预告含金量": 18,
        "报告期": 11, "淘汰原因": 26, "人工结论": 16, "吸/派": 9}


def write_sheet(ws, title, rows, mkt, note=""):
    ws.sheet_view.showGridLines = False
    ws.cell(1, 1, f"{title} · 大盘{mkt['gate']} 近25日派发日{mkt['dist']} · {datetime.now():%Y-%m-%d %H:%M}"
                  + (f" · {note}" if note else "")).font = Font(bold=True, size=12, color="1F2937")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(COLS))
    for j, (name, key) in enumerate(COLS, 1):
        c = ws.cell(2, j, name)
        c.font = GH_F; c.fill = fill("374151"); c.alignment = WRAP; c.border = BORDER
    for i, d in enumerate(rows, 3):
        for j, (name, key) in enumerate(COLS, 1):
            val = d.get(key, "—")
            if val is None or val == "":
                val = "—"
            c = ws.cell(i, j, val); c.font = CELL_F; c.border = BORDER
            c.alignment = LEFT if name in LEFT_COLS else WRAP
    ws.freeze_panes = "F3"
    for j, (name, key) in enumerate(COLS, 1):
        ws.column_dimensions[get_column_letter(j)].width = WMAP.get(name, 8.6)
    ws.row_dimensions[2].height = 30


def write_dropped(ws, dropped):
    ws.sheet_view.showGridLines = False
    ws.cell(1, 1, "预筛阶段淘汰（未跑 CANSLIM）：ST/退市、无市值、市值低于门槛").font = Font(bold=True, size=12)
    ws.merge_cells("A1:F1")
    heads = ["大类", "细分行业", "代码", "名称", "总市值(亿)", "淘汰原因"]
    for j, h in enumerate(heads, 1):
        c = ws.cell(2, j, h); c.font = GH_F; c.fill = fill("374151"); c.alignment = WRAP; c.border = BORDER
    for i, d in enumerate(dropped, 3):
        for j, v in enumerate([d["bucket"], d["ind"], d["code"], d["name"], d["cap_yi"], d["drop"]], 1):
            c = ws.cell(i, j, v if v is not None else "—"); c.font = CELL_F; c.border = BORDER
            c.alignment = LEFT if j in (1, 2, 4, 6) else WRAP
    for j, w in enumerate([13, 12, 9, 11, 11, 20], 1):
        ws.column_dimensions[get_column_letter(j)].width = w


# ---------------- 主流程 ----------------
def main(argv):
    min_cap = 50.0
    buckets_want, list_only, fast, out_name, limit = None, False, True, None, None
    brand_only = False
    i = 0
    while i < len(argv):
        a = argv[i]
        if a == "--min-cap":
            min_cap = float(argv[i + 1]); i += 2
        elif a == "--full":
            min_cap = 0.0; i += 1
        elif a == "--brand":
            brand_only = True; i += 1
        elif a == "--list-only":
            list_only = True; i += 1
        elif a == "--slow":                    # 带机构 I（慢，易限流）
            fast = False; i += 1
        elif a == "--limit":
            limit = int(argv[i + 1]); i += 2
        elif a == "--out":
            out_name = argv[i + 1]; i += 2
        elif a == "--bucket":
            buckets_want = []
            i += 1
            while i < len(argv) and not argv[i].startswith("--"):
                buckets_want.append(argv[i]); i += 1
        else:
            i += 1

    print("=" * 78)
    print(f"消费行业 CANSLIM 全量快筛 · {datetime.now():%Y-%m-%d %H:%M}")
    print("=" * 78)
    print("① 全市场枚举")
    uni = fetch_universe()
    if not uni:
        print("枚举失败（限流？），过几分钟重试"); return 1
    keep, dropped, unmatched = classify(uni, min_cap, buckets_want, brand_only)
    print(f"  全A股 {len(uni)} 只 → 消费口径 {len(keep) + len(dropped)} 只 "
          f"→ 预筛保留 {len(keep)} 只，淘汰 {len(dropped)} 只（门槛 市值≥{min_cap}亿 + 剔ST/退"
          + ("，--brand:已剔造纸/包装/纺纱/养殖等B2B与强周期" if brand_only else "") + "）")
    print("\n  各大类保留数：")
    bc = Counter(x["bucket"] for x in keep)
    for b in BUCKETS:
        if bc.get(b):
            print(f"    {b:<14}{bc[b]:>3} 只")
    if unmatched:
        print("\n  ⚠️ 以下行业含消费字样但未归类（可加进 BUCKETS）：",
              ", ".join(f"{k}({v})" for k, v in unmatched.most_common(12)))
    if limit:
        keep = keep[:limit]
        print(f"\n  --limit 生效，只跑前 {len(keep)} 只")
    if list_only:
        print("\n--list-only：到此为止，未取财务数据。去掉该参数即开始打分。")
        for d in keep:
            print(f"    {d['bucket']:<14}{d['name']:<9}{d['code']}  {d['cap_yi']}亿  {d['ind']}")
        return 0

    print("\n② H1 业绩预告（半年报8月才出，预告是当下的二季度信号）")
    fc = fetch_forecast()

    print(f"\n③ CANSLIM 打分 {len(keep)} 只{' [fast:跳过机构接口]' if fast else ' [含机构I]'}")
    idx = kline_full("sh000300")
    mkt = {"gate": market_gate([r["c"] for r in idx]), "dist": distribution_days(idx) if idx else "—"}
    print(f"  M 闸门: {mkt['gate']}  近25日派发日 {mkt['dist']}")
    tag = "".join(buckets_want) if buckets_want else f"cap{int(min_cap)}"
    cp = cache_path(tag)
    cache = load_cache(cp)
    if cache:
        print(f"  发现今日缓存 {len(cache)} 只，跳过已完成的")
    t0 = time.time()
    rows, fails, broken = [], [], []
    for n, item in enumerate(keep, 1):
        code = item["code"]
        if code in cache:
            d = cache[code]
        else:
            d = None
            for attempt in range(2):
                try:
                    d = score(code, idx, fast=fast)
                except Exception as e:
                    d = {"code": code, "name": item["name"], "hit": "—",
                         "verdict": f"[取数失败]{type(e).__name__}"}
                # 新浪K线被限流会让 S/L 假性"行情中断"，歇一下重来一次
                if attempt == 0 and str(d.get("s_state", "")).startswith("⚪") \
                        and str(d.get("l_state", "")).startswith("⚪"):
                    time.sleep(5.0)
                    continue
                break
            if d.get("hit") == "—":
                fails.append(code)
            elif str(d.get("s_state", "")).startswith("⚪"):
                broken.append(code)
            cache[code] = d
            if n % 10 == 0:
                save_cache(cp, cache)
            time.sleep(0.35)
            if n % 40 == 0:
                time.sleep(3.0)
        d["bucket"], d["ind"], d["cap0"] = item["bucket"], item["ind"], item["cap_yi"]
        f = fc.get(code) or {}
        d["fc_type"], d["fc_profit"] = f.get("type"), f.get("profit_yi")
        d["fc_kcf"], d["fc_pnp"] = f.get("kcf"), f.get("pnp")
        # 归母远高于扣非 → 增长靠非经常性损益(卖资产/补贴/投资收益)，不是主业
        if isinstance(d["fc_kcf"], (int, float)) and isinstance(d["fc_pnp"], (int, float)):
            gap = d["fc_pnp"] - d["fc_kcf"]
            d["fc_quality"] = ("⚠归母靠非经常性" if gap >= 20 else
                               "🟢扣非更强" if gap <= -10 else "🟡口径一致")
        elif isinstance(d["fc_pnp"], (int, float)) and d["fc_kcf"] is None:
            d["fc_quality"] = "⚠只披露归母"
        else:
            d["fc_quality"] = "—"
        d["tier"], d["why_out"] = tier_of(d)
        rows.append(d)
        el = time.time() - t0
        eta = el / n * (len(keep) - n)
        sys.stdout.write(f"\r  [{n}/{len(keep)}] {item['name'][:6]:<7}{code} "
                         f"达标{d.get('hit','—')} {d['tier']}  已用{el/60:.1f}分 剩~{eta/60:.1f}分   ")
        sys.stdout.flush()
    save_cache(cp, cache)
    print(f"\n  完成，用时 {(time.time()-t0)/60:.1f} 分钟"
          + (f"，取数失败 {len(fails)} 只: {fails}" if fails else "")
          + (f"，K线缺失(S/L不可信) {len(broken)} 只: {broken}" if broken else ""))

    tier_order = {"🔥重点": 0, "⭐候选": 1, "👀观察": 2, "❌淘汰": 3}
    border = {b: i for i, b in enumerate(BUCKETS)}
    rows.sort(key=lambda d: (tier_order.get(d["tier"], 9), -hitnum(d),
                             border.get(d.get("bucket"), 99), -(d.get("cap0") or 0)))
    hot = [d for d in rows if d["tier"] in ("🔥重点", "⭐候选")]

    wb = Workbook()
    build_desc(wb.active); wb.active.title = "① 指标说明"
    write_sheet(wb.create_sheet("② 重点池"), "消费行业 · 重点池（🔥重点 3~4/4 + ⭐候选）", hot, mkt,
                note=f"{len(hot)}只，照这张去看财报")
    write_sheet(wb.create_sheet("③ 全部结果"), "消费行业 · 全部打分结果（含淘汰原因）", rows, mkt,
                note=f"{len(rows)}只")
    for b in BUCKETS:
        sub = [d for d in rows if d.get("bucket") == b]
        if sub:
            write_sheet(wb.create_sheet(b[:28]), f"消费行业 · {b}", sub, mkt, note=f"{len(sub)}只")
    write_dropped(wb.create_sheet("⑨ 预筛淘汰"), dropped)
    out = f"CANSLIM-{out_name}.xlsx" if out_name else "CANSLIM-消费行业快筛.xlsx"
    wb.save(os.path.join(HERE, out))

    print("\n" + "=" * 78)
    print(f"已生成 {out}  |  {len(rows)} 只打分，重点池 {len(hot)} 只")
    print("=" * 78)
    tc = Counter(d["tier"] for d in rows)
    print("分层：" + "  ".join(f"{k} {tc.get(k,0)}只" for k in tier_order))
    print("\n【🔥重点 + ⭐候选】照这个名单去翻财报：")
    for d in hot:
        inc = fc_main(d)
        fcs = ""
        if isinstance(inc, (int, float)):
            fcs = f" H1预告{d['fc_type']}{inc:+.0f}%(扣非口径)" if isinstance(d.get("fc_kcf"), (int, float)) \
                  else f" H1预告{d['fc_type']}{inc:+.0f}%(仅归母)"
        elif d.get("fc_type"):
            fcs = f" H1预告{d['fc_type']}"
        else:
            fcs = " 无H1预告"
        q = d.get("fc_quality") or ""
        print(f"  {d['tier']} {d.get('bucket',''):<14}{d.get('name','?'):<9}{d['code']} "
              f"达标{d.get('hit','—')} {d.get('verdict','')}{fcs}"
              + (f" {q}" if q.startswith("⚠") else "")
              + (f"  ←{d['why_out']}" if d.get("why_out") else ""))
    print("\n注：达标X/4 只算 C·A·S·L；M 是闸门；半年报未披露前 C 用的是 Q1，"
          "二季度看 H1预告列。分层是粗筛，买点/底部形态仍需人工按 framework.md 判断。")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
