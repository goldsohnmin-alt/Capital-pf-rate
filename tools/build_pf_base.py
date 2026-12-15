"""여전사 PF 금리 사이트(index.html)가 읽는 월별 기초 자료 base.json 을 만든다.
이 PC에만 있는 자료를 쓰므로 PC에서 가끔(한 달에 한 번쯤) 돌린다. 안 돌려도 페이지는
daily-site 의 history.json 으로 그 뒤 날짜를 스스로 이어 붙인다.
- 은행채(금융채 I: 은행채 AAA·산금채·중금채): bk_hist.csv(KOFIA 월말, fetch_bank_hist.py) + history.json 행 14·12·13
- 여전채·국고채: yj_hist.csv(AA+~A0)·yj_hist_low.csv(A-·BBB)(KOFIA 월말, 2023-01~2026-08) + docs/history.json(2026-09~)
- IRS 1~5Y: 한국자금중개 엑셀 주소(2023-12-11 이후만 있음), 월말 이전 마지막 날
- CD91·CP91: spc_rates ecos_daily.csv, 없으면 history.json 참고값
- PF 단기물: pf_dash/issues.csv 월 중앙값(10건 이상인 달)
실행: C:\\dev\\daily-site\\.venv\\Scripts\\python.exe C:\\dev\\capital_pf\\tools\\build_pf_base.py"""
import csv
import io
import json
import os
import statistics as st
import datetime as dt

import pandas as pd
import requests

ROOT = r"C:\dev\daily-site"          # history.json, pf_dash 자료
PROJ = r"C:\dev\capital_pf"
HERE = os.path.join(PROJ, "data")
OUT = os.path.join(PROJ, "base.json")
TEN = ["3월", "6월", "9월", "1년", "1년6월", "2년", "2년6월", "3년"]
G = {17: "AA+", 18: "AA0", 19: "AA-", 20: "A+", 21: "A0", 22: "A-", 23: "BBB"}

# 1) 여전채·국고채 월말
cur = {}
with open(os.path.join(HERE, "yj_hist.csv"), encoding="utf-8") as f:
    for r in csv.DictReader(f):
        cur.setdefault(r["date"][:7], (r["date"], {}))[1][r["grade"]] = [round(float(r[t]), 3) for t in TEN]
# 여전채 A-·BBB (fetch_yj_low.py, 같은 월말 날짜)
with open(os.path.join(HERE, "yj_hist_low.csv"), encoding="utf-8") as f:
    for r in csv.DictReader(f):
        if r["grade"] != "KTB" and r["date"][:7] in cur:
            cur[r["date"][:7]][1][r["grade"]] = [round(float(r[t]), 3) for t in TEN]
# 은행채 월말 (은행 탭): BK=은행채 AAA, KDB=산금채, IBK=중금채
bk = {}
BK_CSV = os.path.join(HERE, "bk_hist.csv")
if os.path.exists(BK_CSV):
    with open(BK_CSV, encoding="utf-8") as f:
        for r in csv.DictReader(f):
            if r["grade"] != "KTB":
                bk.setdefault(r["date"][:7], {})[r["grade"]] = [round(float(r[t]), 3) for t in TEN]
BKROW = {14: "BK", 12: "KDB", 13: "IBK"}
h = json.load(open(os.path.join(ROOT, "docs", "history.json"), encoding="utf-8"))
ref = {}
for d in sorted(h):
    v = h[d] if isinstance(h[d], dict) else {}
    ref[d] = v.get("ref") or {}
    mx = v.get("matrix")
    if not mx or len(mx) != 43 or d[:7] < "2026-09":
        continue
    cur[d[:7]] = (d, {g: [round(x, 3) for x in mx[i][:8]] for i, g in {0: "KTB", **G}.items()})
    if all(x is not None for i in BKROW for x in mx[i][:8]):
        bk[d[:7]] = {g: [round(x, 3) for x in mx[i][:8]] for i, g in BKROW.items()}

# 2) IRS (한국자금중개) - 받은 것은 irs_hist.csv 에 두고 모자란 뒷부분만 다시 받는다
IRS_CSV = os.path.join(HERE, "irs_hist.csv")
irs = {}
if os.path.exists(IRS_CSV):
    with open(IRS_CSV, encoding="utf-8") as f:
        irs = {r["date"]: [float(r[k]) for k in ("1Y", "2Y", "3Y", "4Y", "5Y")] for r in csv.DictReader(f)}
start = max(irs) if irs else "2023-12-01"
r = requests.get(f"https://www.kmbco.com/kor/rate/deri_rate_excel.do?sDate={start}&eDate={dt.date.today()}&dType=IRS",
                 headers={"User-Agent": "Mozilla/5.0", "Referer": "https://www.kmbco.com/kor/rate/deri_rate.do"}, timeout=60)
t = pd.read_excel(io.BytesIO(r.content))
for _, x in t.iterrows():
    s = "".join(ch for ch in str(x.iloc[0]) if ch.isdigit())
    if len(s) == 6:
        irs["20" + s[:2] + "-" + s[2:4] + "-" + s[4:]] = [float(x[k]) for k in ("1Y", "2Y", "3Y", "4Y", "5Y")]
with open(IRS_CSV, "w", newline="", encoding="utf-8") as f:
    w = csv.writer(f)
    w.writerow(["date", "1Y", "2Y", "3Y", "4Y", "5Y"])
    for d in sorted(irs):
        w.writerow([d, *irs[d]])
IRS_DATES = sorted(irs)


def irs_at(d):
    """d 이전(같은 날 포함) 마지막 IRS 곡선. 5영업일 넘게 떨어지면 없음."""
    c = [x for x in IRS_DATES if x <= d]
    if not c or (dt.date.fromisoformat(d) - dt.date.fromisoformat(c[-1])).days > 7:
        return None
    return irs[c[-1]]


# 3) CD·CP, PF
cp, cd = {}, {}
with open(r"C:\dev\spc_rates\output\ecos_daily.csv", encoding="utf-8") as f:
    for r in csv.DictReader(f):
        if r["cp91"]:
            cp[r["date"][:7]] = float(r["cp91"])
        if r["cd91"]:
            cd[r["date"][:7]] = float(r["cd91"])
pf = {}
with open(os.path.join(ROOT, "output", "pf_dash", "issues.csv"), encoding="utf-8") as f:
    for r in csv.DictReader(f):
        if r["rate"]:
            pf.setdefault(r["month"], []).append(float(r["rate"]))

rows = []
for m in sorted(cur):
    d, g = cur[m]
    k = g.pop("KTB", None)
    if len(g) != 7 or not k:
        print("빠진 등급", m, list(g))
        continue
    rf = ref.get(d, {})
    rows.append({"m": m, "d": d, "y": g, "k": k,
                 "cd": cd.get(m, rf.get("CD(91일)")), "cp": cp.get(m, rf.get("CP(91일)")),
                 "s": irs_at(d),
                 "pf": round(st.median(pf[m]), 3) if len(pf.get(m, [])) >= 10 else None})
    if len(bk.get(m, {})) == 3:
        rows[-1]["b"] = bk[m]
# 한국자금중개 IRS가 없는 달(2023-11 이전): 개인 DB(C:\dev\rates_db)의 IRS 3년(민평 일별)으로 1·2년을 추정
#   IRS tY ≈ 국고 tY + (IRS 3Y − 국고 3Y). 2023-12~2026-11 실제 2년물 대비 평균 오차 0.04%p
import sqlite3  # noqa: E402
DBP = r"C:\dev\rates_db\rates.sqlite"
if os.path.exists(DBP):
    i3 = dict(sqlite3.connect(DBP).execute("SELECT date, irs_3Y FROM irs3y_best").fetchall())
    keys = sorted(i3)
    for x in rows:
        if x["s"]:
            continue
        c = [k for k in keys if k <= x["d"]]
        if c and (dt.date.fromisoformat(x["d"]) - dt.date.fromisoformat(c[-1])).days <= 7:
            sp = i3[c[-1]] - x["k"][7]
            x["s"] = [round(x["k"][3] + sp, 4), round(x["k"][5] + sp, 4), i3[c[-1]], None, None]
            x["se"] = 1
# 이번 달(월말 전)은 페이지가 history.json 으로 붙이므로 지난달 말까지만 넣는다
this_month = sorted(h)[-1][:7]
rows = [x for x in rows if x["m"] < this_month]
os.makedirs(os.path.dirname(OUT), exist_ok=True)
pfm = {m: round(st.median(v), 3) for m, v in pf.items() if len(v) >= 10 and m >= this_month}
json.dump({"made": str(dt.date.today()), "rows": rows, "pf": pfm},open(OUT, "w", encoding="utf-8"),
          ensure_ascii=False, separators=(",", ":"))
print(len(rows), "개월", rows[0]["m"], "~", rows[-1]["m"], "IRS 있는 달", sum(1 for x in rows if x["s"]),
      os.path.getsize(OUT) // 1024, "KB")
