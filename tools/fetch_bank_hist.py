"""은행채(금융채 I: 산금채·중금채·AAA) 월말 금리를 KOFIA 채권시가평가수익률 표에서 받아 yj_hist.csv 에 쌓는다.
이미 받은 날짜는 건너뛴다(다시 실행하면 이어서 받음). 2026-09 이후는 history.json 에 날마다 있으므로 받지 않는다."""
import csv
import datetime as dt
import os
import sys
import time

ROOT = r"C:\dev\daily-site"
sys.path.insert(0, ROOT)
os.chdir(ROOT)
import collectors_v6 as c  # noqa: E402

OUT = r"C:\dev\capital_pf\data\bk_hist.csv"
ROWS = {0: "KTB", 17: "AA+", 18: "AA0", 19: "AA-", 20: "A+", 21: "A0"}
TEN = ["3월", "6월", "9월", "1년", "1년6월", "2년", "2년6월", "3년"]

from io import StringIO  # noqa: E402
import pandas as pd  # noqa: E402


def labeled(html):
    """표 이름 열(종류·신용등급)로 국고채와 금융채 II 행을 찾는다(옛 날짜는 행 수가 달라서)."""
    for t in pd.read_html(StringIO(html)):
        t = c._flat_columns(t.copy())
        if sum(1 for x in t.columns if x in c.MATURITIES) < 14:
            continue
        lab = [x for x in t.columns if x not in c.MATURITIES]
        kind = t[lab[0]].astype(str).where(lambda v: v.str.strip().ne("") & v.ne("nan")).ffill()
        grade = t[lab[2] if len(lab) > 2 else lab[-1]].astype(str).str.strip()
        out = {}
        for i in range(len(t)):
            k = str(kind.iloc[i])
            if "국채" in k and not out.get("KTB") and "국고" in " ".join(str(t[x].iloc[i]) for x in lab):
                out["KTB"] = {m: float(t[m].iloc[i]) for m in TEN}
            gi = grade.iloc[i].replace(" ", "")
            if "금융채" in k and "II" not in k and gi in ("AAA(산금채)", "AAA(중금채)", "AAA"):
                out[{"AAA(산금채)": "KDB", "AAA(중금채)": "IBK", "AAA": "BK"}[gi]] = {m: float(t[m].iloc[i]) for m in TEN}
        if len(out) == 4:
            return out
        raise RuntimeError(f"행을 다 못 찾음: {sorted(out)} / 표 {t.shape}")
    raise RuntimeError("표 없음")


hol = c.get_holiday_set_from_csv("holidays.csv")


def month_end(y, m):
    d = dt.date(y + (m == 12), m % 12 + 1, 1)
    return c.get_prev_business_day(d, hol)


dates = [month_end(y, m) for y in range(2021, 2027) for m in range(1, 13) if (2023, 1) <= (y, m) <= (2026, 8)]
done = set()
if os.path.exists(OUT):
    with open(OUT, encoding="utf-8") as f:
        done = {r["date"] for r in csv.DictReader(f)}
todo = [d for d in dates if d.isoformat() not in done]
print(f"받을 날짜 {len(todo)}개 / 전체 {len(dates)}개", flush=True)
new = not os.path.exists(OUT)
drv = c.make_driver(headless=True)
try:
    with open(OUT, "a", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        if new:
            w.writerow(["date", "grade"] + TEN)
        for i, d in enumerate(todo, 1):
            try:
                c.scrape_kofia_bond_matrix(drv, d)
                rows = labeled(drv.page_source)
                for g in ["KTB", "KDB", "IBK", "BK"]:
                    w.writerow([d.isoformat(), g] + [rows[g][t] for t in TEN])
                f.flush()
                print(f"{i}/{len(todo)} {d} 완료 (은행채 AAA 2년 {rows['BK']['2년']})", flush=True)
            except Exception as e:  # noqa: BLE001
                print(f"{i}/{len(todo)} {d} 실패: {e}", flush=True)
                try:
                    drv.quit()
                except Exception:  # noqa: BLE001
                    pass
                drv = c.make_driver(headless=True)
            time.sleep(1)
finally:
    drv.quit()
print("끝", flush=True)
