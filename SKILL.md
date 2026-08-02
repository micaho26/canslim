---
name: canslim
description: "Score Chinese A-share stocks with a calibrated CANSLIM model and generate Excel reports. Rates C (current quarterly earnings), A (annual earnings + ROE), S (supply/demand via volume), L (relative strength) as X/4, gated by M (market direction from CSI 300 moving averages and distribution days), with CFPS earnings-quality and institutional-ownership checks as supporting signals. Pulls live data from public endpoints (Eastmoney financials, Sina daily K-line, Tencent quotes, Eastmoney F10 institutional) with no API key. Also batch-screens a whole supply chain into a categorised spreadsheet. A股 CANSLIM 选股打分与 Excel 报表 · 七要素体检卡 · 产业链批量快筛。Triggers on: canslim, 跑一下canslim, 给这几只打分, canslim报表, 这几只票体检, 产业链快筛, score these tickers, screen this sector — plus a 6-digit A-share code or an industry name. Decision support only, never a buy or sell signal."
license: MIT — full terms in LICENSE
---

# canslim — A-share CANSLIM scoring + Excel reports

A CANSLIM implementation calibrated letter-by-letter against O'Neil's *How to Make Money in Stocks*, then turned into a **runnable engine for Chinese A-shares**. Give it a list of codes, get a seven-factor scorecard and an Excel report.

**The full framework — definitions, thresholds, data sources, and where the script falls short of textbook CANSLIM — is in [`references/framework.md`](references/framework.md). Read it before interpreting any output.**

> **This is decision support, not a trading signal.** Meeting X/4 is a *screening starting point*, nothing more. Entry timing, base formation, and sector-leadership judgement are explicitly left to the human.

## Setup

Python 3.9+. Standard library only for the engine; `openpyxl` only if you want `.xlsx` output.

```bash
pip install -r requirements.txt   # openpyxl, for Excel reports
```

## How to run

```bash
# Console scorecard for a few codes
python3 scripts/canslim_cn.py 688017 300124 002472

# Full Excel report (46 columns, includes institutional ownership)
python3 scripts/build_canslim_report.py 688017 300124 002472

# Batch screen: --fast skips the heaviest endpoint (rate-limit protection),
# --out splits output per category
python3 scripts/build_canslim_report.py --fast --out 减速器 688017 002472 002896 603915 300258

# Robotics supply chain: 34 names summarised into 8 categories
python3 scripts/run_robot_scan.py

# Consumer sector screen with market-cap floor and category grouping
python3 scripts/run_consumer_scan.py --min-cap 50 --limit 80
```

**Codes**: 6 digits. Shanghai starts with `6`, Shenzhen with `0` or `3`. **Hong Kong, US, and unlisted are not supported** — an IPO has to trade long enough to form a base before CANSLIM entry logic means anything.

**Rate limits**: the engine paces itself (0.4s between names, a 3s pause every 40). For large batches use `--fast` and keep it to ≤50 names per run. A throttled field returns ⚪ rather than a wrong number — wait a few minutes and re-run just those codes.

## What the score means

- **X/4 counts C, A, S, L only.** Each 🟢 is one point.
- **N is deliberately excluded from automatic scoring.** "New" — new product, new management, new industry conditions — is qualitative. Judge it yourself; the script would only fake it.
- **M is a gate, not a component.** CSI 300 against its 50/200-day moving averages, plus distribution days in the last 25 sessions (≥3–5 is a warning). Red light means hold off regardless of how good the individual name looks.
- **CFPS (cash flow per share vs EPS) and I (institutional ownership) are supporting checks**, not counted in X/4.
- Thresholds: C non-recurring net profit YoY ≥25% · A net profit ≥25% and ROE ≥15% · S volume ratio ≥1.2 · L 6-month excess return vs CSI 300 ≥20%.

## How to interpret the output

1. **Read M first.** Red light or a high distribution-day count means the market is against you; a great individual name still gets held back.
2. **Scan X/4 and the machine verdict column.** Shortlist the 3/4 and 4/4 names.
3. **Then look manually** at what the script cannot judge: is A a *turnaround* (weaker foundation, needs a much stronger C)? Is C accelerating or decelerating? Does CFPS confirm earnings quality? Is institutional ownership early-stage sponsorship or retail chasing a top via passive ETFs? Is a low PE a value trap?
4. **Entry point, base formation, sector leadership, and fund-manager quality are handwork.** Judge them against `references/framework.md`.

Optional personal context: copy `templates/positions.md` and `templates/investment-plan.md` somewhere private and fill them in. When present, they let position-sizing and plan-fit be considered alongside the score. They are templates on purpose — no holdings ship with this skill.

## Token economy

The scripts are plain local programs. **Running them in a terminal costs no model usage at all.** Do routine scanning yourself and read the machine-verdict column. Bring an agent in only for deep interpretation of a shortlisted name, and preferably in a fresh short conversation — accumulated context is what actually burns budget.

## Limits

- A-shares only. No Hong Kong, no US, no pre-IPO.
- No short-term price prediction, and no buy/sell recommendation.
- Data comes from free public endpoints and can throttle. A ⚪ means "not retrieved", not "zero".
- The engine does not evaluate: base/chart formation, pivot entry points, sector leadership ranking, follow-through-day counting, or active-fund quality. Those need `references/framework.md` and your own judgement.
