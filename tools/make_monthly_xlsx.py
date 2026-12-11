"""계산기(docs/pf)와 같은 산식으로 월별 요구금리를 엑셀로 뽑는다. 값은 수식으로 넣어 가정을 바꾸면 다시 계산된다.
만기는 2년, 등급은 AA- 고정(계산기 기본값). 금리 단위는 %(4.25 = 4.25%)."""
import json
import os

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = r"C:\dev\daily-site"
OUT = r"C:\dev\capital_pf\data\pf_monthly.xlsx"
b = json.load(open(r"C:\dev\capital_pf\base.json", encoding="utf-8"))
h = json.load(open(os.path.join(ROOT, "docs", "history.json"), encoding="utf-8"))

# ---- 월별 자료: 페이지와 같은 방식 ----
rows = []
for r in b["rows"]:
    src = ("민평 IRS 3Y로 추정" if r.get("se") else "한국자금중개 IRS") if r["s"] else "국고채 대용"
    rows.append([r["m"], r["d"], r["y"]["AA-"][5], r["y"]["A+"][5], r["k"][5],
                 r["s"][1] if r["s"] else r["k"][5], src, r["cd"], r["cp"], r["pf"]])
B = b["rows"][-1]
byM = {}
for d in sorted(h):
    v = h[d]
    mx = v.get("matrix") if isinstance(v, dict) else None
    if not mx or len(mx) != 43 or d[:7] <= B["m"]:
        continue
    if any(x is None for i in (0, 17, 18, 19, 20, 21) for x in mx[i][:8]):
        continue
    byM[d[:7]] = (d, mx, v.get("ref") or {})
for m in sorted(byM):
    d, mx, rf = byM[m]
    i3 = rf.get("IRS(3Y)")
    s2 = B["s"][1] + i3 - B["s"][2] if (B["s"] and i3 is not None) else None
    rows.append([m, d, mx[19][5], mx[20][5], mx[0][5], s2 if s2 is not None else mx[0][5],
                 "IRS 3년 변동만큼 이동" if s2 is not None else "국고채 대용",
                 rf.get("CD(91일)"), rf.get("CP(91일)"), (b.get("pf") or {}).get(m)])

# 한국자금중개 IRS가 없는 달(2023-11 이전): 개인 DB(C:\dev\rates_db, 업무용 민평 엑셀)의 IRS 3년으로 2년을 추정
#   IRS 2Y ≈ 국고 2Y + (IRS 3Y − 국고 3Y). 2023-12~2026-11 실제값과 비교하면 평균 0.04%p 차이(국고채 대용은 0.06%p)
import sqlite3  # noqa: E402
DBP = r"C:\dev\rates_db\rates.sqlite"
if os.path.exists(DBP):
    irs3 = dict(sqlite3.connect(DBP).execute("SELECT date, irs_3Y FROM irs3y_best").fetchall())
    keys = sorted(irs3)
    ktb3 = {r["m"]: r["k"][7] for r in b["rows"]}
    for row in rows:
        if row[6] != "국고채 대용" or row[0] not in ktb3:
            continue
        c = [k for k in keys if k <= row[1]]
        if c:
            row[5] = row[4] + irs3[c[-1]] - ktb3[row[0]]
            row[6] = "민평 IRS 3Y로 추정"

F = "Arial"
blue, black, green = Font(name=F, color="0000FF"), Font(name=F), Font(name=F, color="008000")
bold = Font(name=F, bold=True)
head = Font(name=F, bold=True, color="FFFFFF")
hfill = PatternFill("solid", fgColor="2B3A47")
yfill = PatternFill("solid", fgColor="FFFF00")
rfill = PatternFill("solid", fgColor="FDE2E0")
thin = Border(bottom=Side(style="thin", color="C4CCD3"))
wb = Workbook()

# ---- 가정 ----
a = wb.active
a.title = "가정"
a["A1"] = "가정 (노란 칸을 바꾸면 '월별' 시트가 다시 계산됩니다)"
a["A1"].font = Font(name=F, bold=True, size=13)
A = [  # 이름, 값, 단위, 근거
    ("등급·만기", "AA- 2년", "", "계산기 기본값. 이 파일은 이 조합으로만 계산"),
    ("조달 가산", 7, "bp", "2년 만기 기본 가산 = 캐피탈사 만기별 조달금리(2026.12 적용) − 11월 말 여전채 AA- 민평. 만기별: 3개월 1, 6개월 10, 9개월 16, 1년 16, 1.5년 9, 2년 7, 2.5년 7, 3년 5bp. 더 얹을 것이 있으면 이 칸에 더함"),
    ("고정금리 비중", 100, "%", "100 = 고정금리 대출, 0 = CD91 연동 변동금리 대출"),
    ("예상손실 EL", 0.2, "%", "업계 의견(PF). 회사 전체 대손부담률은 0.1~0.5%(한국신용평가)"),
    ("운영비 OPEX", 0.9, "%", "업계 의견(PF). 회사 전체 판관비 ÷ 총자산 평잔은 약 1.3%"),
    ("EL 시기별 조정", "시장", "", "고정 / 시장 / 실적 / PF 중 하나. 이번 달(마지막 줄) EL은 입력값 그대로"),
    ("시장 연동 민감도", 0.5, "배", "그 달 EL = EL + 민감도 × (그 달 − 마지막 달 여전채 A+ − AA- 2년 스프레드)"),
    ("PF 연동 민감도", 0.1, "배", "그 달 EL = EL + 민감도 × (그 달 − 마지막 달 PF 단기물 − CP91, 각각 그 달까지 3개월 평균). 2023-01처럼 단기자금시장 경색 때 튀는 것을 줄이려고 평균·0.1을 씀"),
    ("자기자본 비중 E", 13, "%", "현대커머셜 조정 레버리지 7.6배(2025.9)의 역수"),
    ("목표 ROE", 10, "%", "Hurdle rate"),
    ("세율", 27.5, "%", "법인세 최고세율 25%(2026 사업연도부터) + 지방소득세 2.5%"),
    ("OPEX 시기별 조정", "회사 연동", "", "고정 / 회사 연동. 회사 연동: 그 달 OPEX = OPEX × 그해 회사 판관비율 ÷ 마지막 달 해의 판관비율(아래 표)"),
]
a.append([])
a.append(["항목", "값", "단위", "근거"])
for c in a[3]:
    c.font, c.fill = head, hfill
for i, (n, v, u, why) in enumerate(A):
    r = 4 + i
    a.cell(r, 1, n).font = black
    c = a.cell(r, 2, v)
    c.font = blue
    if i > 0:
        c.fill = yfill
    a.cell(r, 3, u).font = black
    a.cell(r, 4, why).font = black
dv = DataValidation(type="list", formula1='"고정,시장,실적,PF"', allow_blank=False)
a.add_data_validation(dv)
dv.add("B9")
dv2 = DataValidation(type="list", formula1='"고정,회사 연동"', allow_blank=False)
a.add_data_validation(dv2)
dv2.add("B15")
# 셀 주소
OPM = "가정!$B$15"
ADD, W, EL, OPEX, MODE, K, KP, E, ROE, TAX = ("가정!$B$5", "가정!$B$6", "가정!$B$7", "가정!$B$8", "가정!$B$9",
                                              "가정!$B$10", "가정!$B$11", "가정!$B$12", "가정!$B$13", "가정!$B$14")
a["A17"] = "실적 연동용 연도별 대손부담률 (%)"
a["A17"].font = bold
a.append(["연도", "대손부담률", "", "근거"])
for c in a[18]:
    c.font, c.fill = head, hfill
ACT = [(2023, 0.4, "한국신용평가 현대커머셜 평가보고서(2025.12.30)"), (2024, 0.2, "같은 보고서"),
       (2025, 0.5, "같은 보고서, 2025.3Q"), (2026, 0.5, "2026 자료 없음 → 2025 값을 그대로 씀")]
for i, (y, v, why) in enumerate(ACT):
    a.cell(19 + i, 1, y).font = black
    a.cell(19 + i, 2, v).font = blue
    a.cell(19 + i, 4, why).font = black
ACT_RNG = "가정!$A$19:$B$22"
a["A31"] = "OPEX 회사 연동용 연도별 판관비율 (판관비 ÷ 총자산 평잔, %)"
a["A31"].font = bold
for j, t in enumerate(["연도", "판관비율", "", "근거"], 1):
    a.cell(32, j, t).font, a.cell(32, j).fill = head, hfill
OPR = [(2023, 1.283, "판관비 1,475억 ÷ 총자산 평잔 114,986억 (한국신용평가 현대커머셜 보고서 2025.12.30)"),
       (2024, 1.312, "1,637억 ÷ 124,808억 (같은 보고서)"),
       (2025, 1.334, "2025.3Q 누적 1,308억 연환산 1,744억 ÷ (2024말 131,348 + 2025.9 130,184)/2 (같은 보고서)"),
       (2026, 1.334, "자료 없음 → 2025 값. 2026 PF 0.9·NPL 0.9·기금 1.4(업계 의견)가 회사 평균과 같은 비율로 움직였다고 가정")]
for i, (y, v, why) in enumerate(OPR):
    a.cell(33 + i, 1, y).font = black
    a.cell(33 + i, 2, v).font = blue
    a.cell(33 + i, 4, why).font = black
OPR_RNG = "가정!$A$33:$B$36"
a.column_dimensions["A"].width = 22
a.column_dimensions["B"].width = 12
a.column_dimensions["C"].width = 6
a.column_dimensions["D"].width = 95
a["A25"] = "산식: 요구금리 = 혼합 CoF × (1 − E) + EL + OPEX + ROE × E ÷ (1 − 세율)"
a["A26"] = "고정 CoF = 여전채 + 조달 가산 / 변동 CoF = CD91 + (여전채 − 같은 만기 IRS) + 조달 가산"
a["A27"] = "파란 글자 = 직접 넣은 값, 검은 글자 = 수식. 금리는 모두 % 단위(4.25 = 4.25%)."
for k in ("A25", "A26", "A27"):
    a[k].font = black
a["A28"] = "자료: 여전채·국고채 금융투자협회(월말, 이번 달은 최근 날짜) / IRS 한국자금중개(2023-11 이전은 업무용 민평 엑셀의 IRS 3년으로 2년을 추정) / CD91·CP91 한국은행 ECOS / PF 단기물 금융투자협회 ABCP·ABSTB 매출금리 월 중앙값(10건 이상)"
a["A28"].font = black

# ---- 월별 ----
from openpyxl.utils import get_column_letter
s = wb.create_sheet("월별")
s["A1"] = "월별 요구금리 (여전채 AA- 2년, 단위 %)"
s["A1"].font = Font(name=F, bold=True, size=13)
s["A2"] = ("C~D열은 결과, E~N열은 자료(파란 글자), O열부터는 '가정' 시트를 쓰는 수식입니다. "
           "마지막 줄이 '이번 달'이며 EL 조정의 기준입니다.")
s["A2"].font = black
# 열 순서: (키, 머리글). 자료 열은 rows 의 순서(월, 기준일, AA-, A+, 국고, IRS, 출처, CD, CP, PF)와 같은 키를 쓴다
COLS = [("m", "월"), ("d", "기준일"), ("req", "요구금리"), ("gap", "PF 단기물 − 요구금리"),
        ("aa", "여전채 AA- 2Y"), ("ap", "여전채 A+ 2Y"), ("ktb", "국고채 2Y"), ("irs", "IRS 2Y"), ("src", "IRS 출처"),
        ("cd", "CD91"), ("cp", "CP91"), ("pf", "PF 단기물 중앙값"),
        ("fix", "고정 CoF"), ("cs", "신용 스프레드"), ("flt", "변동 CoF"), ("cof", "혼합 CoF"),
        ("sp", "A+ − AA-"), ("pfs", "PF − CP91"), ("pfa", "PF − CP91 3개월 평균"),
        ("e_fix", "EL 고정"), ("e_mkt", "EL 시장"), ("e_act", "EL 실적"), ("e_pf", "EL PF"), ("el", "적용 EL"),
        ("fund", "조달비용 CoF×(1−E)"), ("opex", "OPEX"), ("cap", "자본비용 CoE")]
C = {k: get_column_letter(i + 1) for i, (k, _) in enumerate(COLS)}
DATA = ["m", "d", "aa", "ap", "ktb", "irs", "src", "cd", "cp", "pf"]
HR = 4
for j, (_, t) in enumerate(COLS, 1):
    c = s.cell(HR, j, t)
    c.font, c.fill = head, hfill
    c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
s.row_dimensions[HR].height = 34
first, last = HR + 1, HR + len(rows)
L = last
for i, row in enumerate(rows):
    r = first + i
    for k, v in zip(DATA, row):
        c = s[f"{C[k]}{r}"]
        c.value = v
        c.font = blue
        if k not in ("m", "d", "src"):
            c.number_format = "0.000"
    x = {k: f"{C[k]}{r}" for k in C}          # 이 줄의 셀
    z = {k: f"${C[k]}${L}" for k in C}        # 마지막 줄(이번 달)
    f = {
        "fix": f"={x['aa']}+{ADD}/100",
        "cs": f"={x['aa']}-{x['irs']}",
        "flt": f"={x['cd']}+{x['cs']}+{ADD}/100",
        "cof": f"={W}/100*{x['fix']}+(1-{W}/100)*{x['flt']}",
        "sp": f"={x['ap']}-{x['aa']}",
        "pfs": f'=IF(OR({x["pf"]}="",{x["cp"]}=""),"",{x["pf"]}-{x["cp"]})',
        "e_fix": f"={EL}",
        "e_mkt": f"=MAX(0,{EL}+{K}*({x['sp']}-{z['sp']}))",
        "e_act": f"={EL}*VLOOKUP(VALUE(LEFT({x['m']},4)),{ACT_RNG},2,FALSE)/VLOOKUP(VALUE(LEFT({z['m']},4)),{ACT_RNG},2,FALSE)",
        "pfa": f'=IF(COUNT({C["pfs"]}{max(first, r - 2)}:{x["pfs"]})=0,"",AVERAGE({C["pfs"]}{max(first, r - 2)}:{x["pfs"]}))',
        "e_pf": f'=IF(OR({x["pfa"]}="",{z["pfa"]}=""),{EL},MAX(0,{EL}+{KP}*({x["pfa"]}-{z["pfa"]})))',
        "el": f'=INDEX({x["e_fix"]}:{x["e_pf"]},MATCH({MODE},{{"고정","시장","실적","PF"}},0))',
        "fund": f"={x['cof']}*(1-{E}/100)",
        "opex": f'={OPEX}*IF({OPM}="회사 연동",VLOOKUP(VALUE(LEFT({x["m"]},4)),{OPR_RNG},2,FALSE)/VLOOKUP(VALUE(LEFT({z["m"]},4)),{OPR_RNG},2,FALSE),1)',
        "cap": f"={ROE}*{E}/100/(1-{TAX}/100)",
        "req": f"={x['fund']}+{x['el']}+{x['opex']}+{x['cap']}",
        "gap": f'=IF({x["pf"]}="","",{x["pf"]}-{x["req"]})',
    }
    for k, fx in f.items():
        c = s[x[k]]
        c.value = fx
        c.font = black
        c.number_format = "0.00;-0.00;-"
    s[x["req"]].font = bold
    s[x["req"]].fill = rfill
    for j in range(1, len(COLS) + 1):
        s.cell(r, j).border = thin
# 요약
Y = C["req"]
sr = last + 2
s.cell(sr, 1, "요약").font = bold
for k, (n, fx) in enumerate([
        ("이번 달 요구금리", f"={Y}{L}"),
        ("최고", f"=MAX({Y}{first}:{Y}{L})"),
        ("최고인 달", f"=INDEX(A{first}:A{L},MATCH(MAX({Y}{first}:{Y}{L}),{Y}{first}:{Y}{L},0))"),
        ("최저", f"=MIN({Y}{first}:{Y}{L})"),
        ("최저인 달", f"=INDEX(A{first}:A{L},MATCH(MIN({Y}{first}:{Y}{L}),{Y}{first}:{Y}{L},0))"),
        ("평균", f"=AVERAGE({Y}{first}:{Y}{L})")]):
    s.cell(sr + 1 + k, 1, n).font = black
    c = s.cell(sr + 1 + k, 2, fx)
    c.font = black
    c.number_format = "0.00"
s[f"{C['irs']}{HR}"].comment = Comment(
    "2023-11 이전은 업무용 민평 엑셀의 IRS 3년으로 추정: 국고 2년 + (IRS 3년 − 국고 3년). 한국자금중개는 최근 3년치만 내려받게 해 줌. 추정 오차는 2023-12~2026-11 실제값 대비 평균 0.04%p, 최대 0.15%p. "
    "2023-12~2026-11 IRS 2년 − 국고채 2년은 평균 +0.02%p(−0.10~+0.21)라 대용 오차는 대개 ±0.1%p 안쪽. "
    "지난달 이후는 지난달 IRS 2년에 IRS 3년의 변동폭을 더한 값.", "계산기")
s[f"{C['pf']}{HR}"].comment = Comment("시공사 보강 ABSTB·ABCP 매출금리 월 중앙값. 투자자 금리라 여전사 대출금리와 같지 않고 흐름 비교용.", "계산기")
for j, (k, _) in enumerate(COLS, 1):
    s.column_dimensions[get_column_letter(j)].width = {"m": 9, "d": 11, "src": 17, "gap": 10}.get(k, 9)
s.freeze_panes = s[f"{C['gap']}{first}"]   # 월·기준일·요구금리는 가로로 넘겨도 보이게
wb.move_sheet("월별", offset=-1)
wb.active = 0
wb.save(OUT)
print(OUT, len(rows), "개월", rows[0][0], "~", rows[-1][0])
