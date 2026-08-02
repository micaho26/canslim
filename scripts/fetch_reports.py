#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
从巨潮资讯网(cninfo)抓 A股财报 PDF —— 沪深两市通吃，纯标准库走系统 curl。

用法:
  python3 fetch_reports.py 002946 605599 003010 002956
  python3 fetch_reports.py --kind 年报 一季报 --since 2025-01-01 002946
  python3 fetch_reports.py --icloud 002946      # 同时拷进 iCloud Drive/财报/ 便于 iPad 读

输出: <skill>/reports/财报PDF/<名称>_<报告名>.pdf（相对本脚本所在目录）
"""
import json, os, subprocess, sys, time
from datetime import datetime, timedelta

HERE = os.path.dirname(os.path.abspath(__file__))
OUTDIR = os.path.join(HERE, "reports", "财报PDF")
ICLOUD = os.path.expanduser("~/Library/Mobile Documents/com~apple~CloudDocs/财报")

# cninfo 公告类别码（深沪通用）
CAT = {"年报": "category_ndbg_szsh", "半年报": "category_bndbg_szsh",
       "一季报": "category_yjdbg_szsh", "三季报": "category_sjdbg_szsh"}


def _post(url, data, tries=3):
    for k in range(tries):
        try:
            r = subprocess.run(["curl", "-s", "-m", "25", "-X", "POST", url,
                                "-H", "User-Agent: Mozilla/5.0",
                                "-H", "Content-Type: application/x-www-form-urlencoded",
                                "-H", "Referer: http://www.cninfo.com.cn/",
                                "-d", data], capture_output=True, timeout=30)
            t = r.stdout.decode("utf-8", "replace").strip()
            if t:
                return json.loads(t)
        except Exception:
            pass
        time.sleep(1.0 + k)
    return None


def org_id(code):
    j = _post("http://www.cninfo.com.cn/new/information/topSearch/query",
              f"keyWord={code}&maxNum=10")
    for r in (j or []):
        if r.get("code") == code:
            return r.get("orgId"), r.get("zwjc")
    return None, None


def announcements(code, oid, cats, since):
    """深市 column=szse，沪市 column=sse；两个都试一遍最稳。
    结束日取 今天+3天：公告常挂在下一个交易日，用"今天"会漏掉刚披露的。"""
    cat = "%3B".join(CAT[c] for c in cats if c in CAT)
    end = (datetime.now() + timedelta(days=3)).strftime("%Y-%m-%d")
    for column in (("sse", "szse") if code[0] == "6" else ("szse", "sse")):
        j = _post("http://www.cninfo.com.cn/new/hisAnnouncement/query",
                  f"pageNum=1&pageSize=40&column={column}&tabName=fulltext&plate="
                  f"&stock={code}%2C{oid}&searchkey=&secid=&category={cat}"
                  f"&trade=&seDate={since}~{end}&isHLtitle=true")
        ann = (j or {}).get("announcements") or []
        if ann:
            return ann
    return []


def download(url, path):
    r = subprocess.run(["curl", "-sL", "-m", "180", "-o", path,
                        "-H", "User-Agent: Mozilla/5.0",
                        "-H", "Referer: http://www.cninfo.com.cn/", url],
                       capture_output=True, timeout=200)
    if r.returncode != 0 or not os.path.exists(path):
        return False
    # PDF 必须以 %PDF 开头，否则是被挡回来的 HTML
    with open(path, "rb") as f:
        if f.read(4) != b"%PDF":
            os.remove(path)
            return False
    return True


def safe(s):
    for ch in '/\\:*?"<>|':
        s = s.replace(ch, "_")
    return s.strip()


def main(argv):
    kinds, since, codes, to_icloud, skip_abstract = ["年报", "一季报"], "2025-01-01", [], False, True
    i = 0
    while i < len(argv):
        a = argv[i]
        if a == "--kind":
            kinds = []
            i += 1
            while i < len(argv) and not argv[i].startswith("--") and argv[i] in CAT:
                kinds.append(argv[i]); i += 1
        elif a == "--since":
            since = argv[i + 1]; i += 2
        elif a == "--icloud":
            to_icloud = True; i += 1
        elif a == "--with-abstract":
            skip_abstract = False; i += 1
        else:
            codes.append(a); i += 1
    if not codes:
        print(__doc__); return 1

    os.makedirs(OUTDIR, exist_ok=True)
    if to_icloud:
        os.makedirs(ICLOUD, exist_ok=True)

    print(f"巨潮资讯网取 {'/'.join(kinds)} · {since} 起 · {len(codes)} 只")
    got, missing = [], []
    for code in codes:
        oid, name = org_id(code)
        if not oid:
            print(f"  {code} 查不到 orgId，跳过"); missing.append(code); continue
        ann = announcements(code, oid, kinds, since)
        if not ann:
            print(f"  {name}({code}) 无匹配公告"); missing.append(code); continue
        print(f"  {name}({code}) 找到 {len(ann)} 份：")
        # 按公告时间倒序，同名只留最新
        ann.sort(key=lambda a: a.get("announcementTime") or 0, reverse=True)
        seen = set()
        for a in ann:
            title = (a.get("announcementTitle") or "").strip()
            if skip_abstract and "摘要" in title:
                continue
            key = title
            if key in seen:
                continue
            seen.add(key)
            url = "http://static.cninfo.com.cn/" + a["adjunctUrl"]
            fn = safe(f"{name}_{code}_{title}") + ".pdf"
            path = os.path.join(OUTDIR, fn)
            if os.path.exists(path) and os.path.getsize(path) > 10000:
                print(f"     已存在 {fn}")
            else:
                ok = download(url, path)
                if not ok:
                    print(f"     ✗ 下载失败 {title}")
                    continue
                print(f"     ✓ {fn}  {os.path.getsize(path)/1e6:.1f}MB")
            got.append(path)
            if to_icloud:
                subprocess.run(["cp", "-f", path, os.path.join(ICLOUD, fn)], capture_output=True)
        time.sleep(0.5)

    print(f"\n共 {len(got)} 份 → {OUTDIR}")
    if to_icloud:
        print(f"已同时拷入 iCloud Drive → {ICLOUD}")
        print("iPad 上：文件 App → iCloud云盘 → 财报 → 长按PDF → 共享 → Notability")
    if missing:
        print("未取到：", missing)
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
