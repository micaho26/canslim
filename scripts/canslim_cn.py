#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
A股 CANSLIM 引擎 v2 —— 纯标准库(走系统curl)，零 pip 安装。
数据源：
  · 财务 = 东方财富 datacenter (RPT_F10_FINANCE_MAINFINADATA)   —— C / A / CFPS / 营收 / 绝对值
  · K线  = 新浪 getKLineData (日线, OHLCV)                       —— N距高 / S量能·吸筹派发 / L / M派发日
  · 实时价/PE/PB/市值 = 腾讯 qt.gtimg.cn                          —— 展示 + 市值分档
  · 机构  = 东方财富 F10 ShareholderResearch                      —— I 基金数/机构比例/ETF占比/股东户数
口径对齐 references/framework.md（费曼校准版）。
v2 变更：N 移出打分(达标改 C·A·S·L=X/4)；加 C/A 绝对值、C近4季趋势+营收、A三年序列+类型、
        S市值分档+吸筹派发、L RS线新高、M派发日、I 机构接入。
用法: python3 canslim_cn.py 688017 300124 002472        # 控制台
      python3 build_canslim_report.py 688017 ...          # 生成 Excel
"""
import json, sys, subprocess, time, statistics as st
from datetime import datetime

UA = "Mozilla/5.0"

def _curl(url, referer="https://quote.eastmoney.com/", gbk=False, tries=3):
    for _ in range(tries):
        try:
            r = subprocess.run(["curl", "-s", "-m", "10", "-H", f"User-Agent: {UA}",
                                "-H", f"Referer: {referer}", url], capture_output=True, timeout=15)
            out = r.stdout.decode("gbk", "replace") if gbk else r.stdout.decode("utf-8", "replace")
            if out.strip():
                return out
        except Exception:
            pass
        time.sleep(0.6)
    raise RuntimeError("取数为空/失败")

def _get(url, referer="https://quote.eastmoney.com/"):
    return json.loads(_curl(url, referer))

def sina_sym(code):
    c = code.split(".")[0]
    return ("sh" if c[0] == "6" else "sz") + c

def em_sec(code):
    c = code.split(".")[0]
    return ("SH" if c[0] == "6" else "SZ") + c

# ---------- 取数 ----------
def financials(code):
    su = code.split(".")[0] + (".SH" if code[0] == "6" else ".SZ")
    url = ("https://datacenter.eastmoney.com/securities/api/data/v1/get?"
           "reportName=RPT_F10_FINANCE_MAINFINADATA&columns=ALL"
           f"&filter=(SECUCODE=%22{su}%22)&pageSize=16&sortColumns=REPORT_DATE&sortTypes=-1")
    return _get(url)["result"]["data"]

def kline_full(sym, datalen=300):
    """新浪日K → [{d,o,h,l,c,v}...]"""
    url = ("https://money.finance.sina.com.cn/quotes_service/api/json_v2.php/"
           f"CN_MarketData.getKLineData?symbol={sym}&scale=240&datalen={datalen}")
    try:
        rows = _get(url, referer="https://finance.sina.com.cn/")
    except Exception:
        return []
    out = []
    for r in rows or []:
        try:
            out.append({"d": r["day"], "o": float(r["open"]), "h": float(r["high"]),
                        "l": float(r["low"]), "c": float(r["close"]), "v": float(r["volume"])})
        except Exception:
            pass
    return out

def quote_tx(code):
    try:
        p = _curl(f"https://qt.gtimg.cn/q={sina_sym(code)}", referer="https://gu.qq.com/", gbk=True).split("~")
        f = lambda x: float(x) if x not in ("", "-", None) else None
        return {"name": p[1], "price": f(p[3]), "pe": f(p[39]) if len(p) > 39 else None,
                "pb": f(p[46]) if len(p) > 46 else None,
                "circ_cap": f(p[44]) if len(p) > 44 else None,     # 流通市值(亿)
                "total_cap": f(p[45]) if len(p) > 45 else None}    # 总市值(亿)
    except Exception:
        return None

def shareholders(code):
    """东财F10股东研究 → 基金数/ETF占比/机构持股比例/股东户数环比。失败返回None。"""
    try:
        j = _get(f"https://emweb.securities.eastmoney.com/PC_HSF10/ShareholderResearch/PageAjax?code={em_sec(code)}",
                 referer="https://emweb.securities.eastmoney.com/")
    except Exception:
        return None
    res = {}
    jj = j.get("jjcg") or []
    if jj:
        d0 = jj[0]["REPORT_DATE"][:10]
        funds = [r for r in jj if r["REPORT_DATE"][:10] == d0]
        res["fund_n"] = len(funds)
        tot = sum((r.get("FREESHARES_RATIO") or 0) for r in funds)
        etf = sum((r.get("FREESHARES_RATIO") or 0) for r in funds if "ETF" in (r.get("HOLDER_NAME") or ""))
        res["etf_ratio"] = round(etf / tot * 100) if tot else 0
        res["fund_date"] = d0
    jg = j.get("jgcc") or []
    agg = [r for r in jg if str(r.get("ORG_TYPE")) == "00"]
    res["org_ratio"] = (agg[0] if agg else (jg[0] if jg else {})).get("TOTAL_SHARES_RATIO")
    gd = j.get("gdrs") or []
    if gd:
        res["holder_chg"] = gd[0].get("TOTAL_NUM_RATIO")
    return res

# ---------- 计算 ----------
def distribution_days(idx, window=25):
    rows = idx[-(window + 1):]
    return sum(1 for k in range(1, len(rows))
               if (rows[k]["c"] - rows[k - 1]["c"]) / rows[k - 1]["c"] <= -0.002 and rows[k]["v"] > rows[k - 1]["v"])

def acc_dist(rows, look=10, base=50):
    if len(rows) < base + look:
        return None
    baseline = st.mean([r["v"] for r in rows[-(base + look):-look]])
    acc = dis = 0
    for r in rows[-look:]:
        rng = r["h"] - r["l"]
        if rng <= 0:
            continue
        pos = (r["c"] - r["l"]) / rng
        heavy = r["v"] >= 1.5 * baseline
        if heavy and pos >= 0.66 and r["c"] >= r["o"]:
            acc += 1
        elif heavy and pos <= 0.34 and r["c"] < r["o"]:
            dis += 1
    return acc, dis

def rs_new_high(closes, idxc, look=120):
    n = min(len(closes), len(idxc), look)
    if n < 20:
        return None
    ratio = [closes[-n + i] / idxc[-n + i] for i in range(n)]
    return ratio[-1] >= max(ratio) * 0.999

def band(total_cap):
    if total_cap is None: return "—"
    return ("超大盘" if total_cap >= 1000 else "大盘" if total_cap >= 300 else
            "中盘" if total_cap >= 100 else "小盘" if total_cap >= 30 else "微盘")

def market_gate(idxc):
    if not idxc: return "🚦⚪ 取数失败"
    last, ma50 = idxc[-1], st.mean(idxc[-50:])
    ma200 = st.mean(idxc[-200:]) if len(idxc) >= 200 else st.mean(idxc)
    above = (last > ma50) + (last > ma200)
    return ["🚦🔴 防守(300在50/200日线下)", "🚦🟡 中性(300在均线间)", "🚦🟢 进攻(300在50/200日线上)"][above]

def pct(x, d=1):
    return f"{x:+.{d}f}%" if isinstance(x, (int, float)) else "—"

def yi(x):
    return round(x / 1e8, 2) if isinstance(x, (int, float)) else None

# ---------- 单票打分 ----------
def score(code, idx, fast=False):
    idxc = [r["c"] for r in idx]
    fin = financials(code)
    latest, annuals = fin[0], [r for r in fin if r["REPORT_DATE"][5:7] == "12"]
    q = quote_tx(code) or {"name": latest.get("SECURITY_NAME_ABBR") or code,
                           "price": None, "pe": None, "pb": None, "total_cap": None, "circ_cap": None}
    rows = kline_full(sina_sym(code))
    closes, vols = [r["c"] for r in rows], [r["v"] for r in rows]
    d = {"code": code, "name": q["name"], "date": datetime.now().strftime("%Y-%m-%d"),
         "price": q["price"], "pe": q["pe"], "pb": q["pb"],
         "total_cap": q["total_cap"], "circ_cap": q["circ_cap"],
         "band": band(q["total_cap"]),
         "total_share": round(q["total_cap"] / q["price"], 2) if q["total_cap"] and q["price"] else None,
         "circ_share": round(q["circ_cap"] / q["price"], 2) if q["circ_cap"] and q["price"] else None}

    # C 当季（扣非同比 + 绝对 + 营收 + 近4季趋势）
    d["rpt"] = (latest.get("REPORT_DATE") or "")[:10]   # 最新财报期(半年报未出时=Q1)
    c = latest.get("KCFJCXSYJLRTZ")
    d["rev"] = yi(latest.get("TOTALOPERATEREVE")); d["rev_tz"] = latest.get("TOTALOPERATEREVETZ")
    d["kcf"] = yi(latest.get("KCFJCXSYJLR")); d["kcf_tz"] = c
    d["pnp"] = yi(latest.get("PARENTNETPROFIT")); d["pnp_tz"] = latest.get("PARENTNETPROFITTZ")
    d["c_state"] = "🟢强" if (c or -1) >= 25 else "🟡弱正" if (c or -1) >= 0 else "🔴负增" if c is not None else "🟡无数据"
    c_ok = 1 if (c or -1) >= 25 else 0
    seq = [r.get("KCFJCXSYJLRTZ") for r in fin[:4] if r.get("KCFJCXSYJLRTZ") is not None]
    if len(seq) >= 2:
        d["c_trend"] = ("加速↑" if seq[0] > seq[1] else "减速↓") + " " + "→".join(f"{x:+.0f}" for x in reversed(seq))
    else:
        d["c_trend"] = "—"

    # C辅助 CFPS
    cf, ea = (annuals[0].get("MGJYXJJE") if annuals else None), (annuals[0].get("EPSJB") if annuals else None)
    d["cfps"], d["eps"] = (round(cf, 2) if cf is not None else None), (round(ea, 2) if ea is not None else None)
    if cf is not None and ea not in (None, 0):
        d["cfps_prem"] = round((cf / ea - 1) * 100)
        d["cfps_state"] = "🟢现金足" if ea > 0 and cf >= ea * 1.2 else "🟡基本匹配" if ea > 0 and cf >= ea else "🔴含金量存疑"
    else:
        d["cfps_prem"], d["cfps_state"] = None, "⚪无数据"

    # A 年度（净利同比 + ROE + 绝对 + 三年序列 + 类型）
    a = annuals[0].get("PARENTNETPROFITTZ") if annuals else None
    roe = annuals[0].get("ROEJQ") if annuals else None
    d["a_pnp"] = yi(annuals[0].get("PARENTNETPROFIT")) if annuals else None
    d["a_tz"], d["roe"] = a, roe
    d["a_state"] = ("🟢强" if (a or -1) >= 25 and (roe or 0) >= 15 else "🔴下滑" if (a or 0) < 0
                    else "🟡一般" if a is not None else "🟡无年报")
    a_ok = 1 if (a or -1) >= 25 and (roe or 0) >= 15 else 0
    ann = [r.get("PARENTNETPROFITTZ") for r in annuals[:3] if r.get("PARENTNETPROFITTZ") is not None]
    d["a_seq"] = "→".join(f"{x:+.0f}" for x in reversed(ann)) if ann else "—"
    d["a_type"] = ("反转型" if ann and min(ann) < 0 and ann[0] > 25 else
                   "稳步" if ann and all(x > 0 for x in ann) else "波动" if ann else "—")

    # S 需求（量能比 + 吸筹派发）
    if len(vols) >= 80:
        ratio = st.mean(vols[-20:]) / st.mean(vols[-80:-20])
        d["vol_ratio"] = round(ratio, 2)
        d["s_state"] = "🟢放量" if ratio >= 1.2 else "🟡平量" if ratio >= 0.8 else "🔴缩量"
        s_ok = 1 if ratio >= 1.2 else 0
    else:
        d["vol_ratio"], d["s_state"], s_ok = None, "⚪行情中断", 0
    ad = acc_dist(rows)
    d["acc_dist"] = f"吸{ad[0]}/派{ad[1]}" if ad else "—"

    # L 相对强度（6月超额 + RS线新高）
    n = 126
    if len(closes) > n and len(idxc) > n:
        rs = (closes[-1] / closes[-n] - 1) * 100 - (idxc[-1] / idxc[-n] - 1) * 100
        d["rs"] = round(rs, 1)
        d["l_state"] = "🟢领先" if rs >= 20 else "🟡同步" if rs >= 0 else "🔴落后"
        l_ok = 1 if rs >= 20 else 0
    else:
        d["rs"], d["l_state"], l_ok = None, "⚪行情中断", 0
    nh = rs_new_high(closes, idxc)
    d["rs_nh"] = "✅新高" if nh else "否" if nh is not None else "—"

    # N 距52周高（仅信息，不计分）
    if closes and q["price"]:
        d["off_high"] = round((max(closes[-250:]) - q["price"]) / max(closes[-250:]) * 100, 1)
    else:
        d["off_high"] = None

    # I 机构（--fast 跳过最重的机构接口）
    sh = None if fast else shareholders(code)
    if fast:
        d["fund_n"] = d["etf_ratio"] = d["org_ratio"] = d["holder_chg"] = None
        d["i_state"] = "⏭fast跳过"
    elif sh:
        d["fund_n"], d["etf_ratio"] = sh.get("fund_n"), sh.get("etf_ratio")
        d["org_ratio"] = round(sh.get("org_ratio"), 2) if sh.get("org_ratio") is not None else None
        d["holder_chg"] = round(sh.get("holder_chg"), 1) if sh.get("holder_chg") is not None else None
        hc = sh.get("holder_chg")
        if hc is not None and hc > 10 and (sh.get("etf_ratio") or 0) >= 50:
            d["i_state"] = "🔴散户追高+ETF被动"
        elif hc is not None and hc < 0:
            d["i_state"] = "🟢筹码集中"
        else:
            d["i_state"] = "🟡中性"
    else:
        d["fund_n"] = d["etf_ratio"] = d["org_ratio"] = d["holder_chg"] = None
        d["i_state"] = "⚪取数失败"

    # 达标 & 机读结论
    hit = c_ok + a_ok + s_ok + l_ok
    d["hit"] = f"{hit}/4"
    greens = [x for x, ok in [("C", c_ok), ("A", a_ok), ("S", s_ok), ("L", l_ok)] if ok]
    reds = [x for x, ok in [("C", c_ok), ("A", a_ok), ("S", s_ok), ("L", l_ok)] if not ok]
    tags = []
    if d["a_type"] == "反转型": tags.append("A反转型")
    if d["cfps_state"] == "🔴含金量存疑": tags.append("现金含量存疑")
    if d["i_state"] == "🔴散户追高+ETF被动": tags.append("散户追高")
    d["verdict"] = f"{hit}/4·强[{','.join(greens) or '无'}]弱[{','.join(reds) or '无'}]" + ("·" + "·".join(tags) if tags else "")
    d["signal"] = ""  # 留给人工
    return d

def collect(codes, fast=False, delay=0.4, batch=40, batch_pause=3.0):
    """防限流：每只票间隔 delay 秒；每 batch 只歇 batch_pause 秒。fast=跳过机构接口。"""
    idx = kline_full("sh000300")
    mkt = {"gate": market_gate([r["c"] for r in idx]), "dist": distribution_days(idx) if idx else "—"}
    out = []
    for i, code in enumerate(codes):
        if i and i % batch == 0:
            time.sleep(batch_pause)
        try:
            out.append(score(code, idx, fast=fast))
        except Exception as e:
            out.append({"code": code, "name": f"[取数失败]{e}", "hit": "—"})
        time.sleep(delay)
    return mkt, out

# ---------- 控制台 ----------
def main(codes, fast=False):
    mkt, data = collect(codes, fast=fast)
    print("=" * 70)
    print(f"A股 CANSLIM v2 · 东财财务+新浪K线+腾讯行情+东财F10机构 · {datetime.now():%Y-%m-%d %H:%M}")
    print(f"M 大盘闸门: {mkt['gate']}   近25日派发日: {mkt['dist']}")
    print("=" * 70)
    for d in data:
        if d.get("hit") == "—":
            print(f"\n■ {d['name']}({d['code']})"); continue
        px = f"现价{d['price']:.2f} PE{d['pe']:.0f} PB{d['pb']:.1f} 总市值{d['total_cap']:.0f}亿({d['band']})" if d.get("price") else "行情暂缺"
        print(f"\n■ {d['name']}({d['code']})  {px}  股本{d.get('total_share')}亿股")
        print(f"  达标 {d['hit']} (C·A·S·L) │ {d['verdict']}")
        print(f"    C 当季  {d['c_state']:<10} 扣非{pct(d['kcf_tz'])}(={d['kcf']}亿) 营收{pct(d['rev_tz'])}(={d['rev']}亿) │ 趋势 {d['c_trend']}")
        print(f"    C辅助   {d['cfps_state']:<10} CFPS{d['cfps']}/EPS{d['eps']} 溢价{pct(d['cfps_prem'],0) if d['cfps_prem'] is not None else '—'}")
        print(f"    A 年度  {d['a_state']:<10} 净利{pct(d['a_tz'])}(={d['a_pnp']}亿) ROE{d['roe']}% │ 三年{d['a_seq']} [{d['a_type']}]")
        print(f"    S 需求  {d['s_state']:<10} 量能×{d['vol_ratio']} │ 近10日{d['acc_dist']}")
        print(f"    L 强度  {d['l_state']:<10} 6月超额{pct(d['rs'])} │ RS线{d['rs_nh']}")
        if d.get("fund_n") is None:
            print(f"    I 机构  {d['i_state']}")
        else:
            print(f"    I 机构  {d['i_state']:<10} 基金{d['fund_n']}只(ETF占{d['etf_ratio']}%) 机构持股{d['org_ratio']}% 户数环比{pct(d['holder_chg']) if d['holder_chg'] is not None else '—'}")
    print("\n" + "=" * 70)
    print("注: 达标X/4只算C·A·S·L; N=新驱动(质化,另立课题); CFPS/I/趋势为辅助不计达标; M为闸门。")

if __name__ == "__main__":
    fast = "--fast" in sys.argv
    codes = [a for a in sys.argv[1:] if not a.startswith("--")]
    main(codes or ["688017", "300124", "002472"], fast=fast)
