# CLAUDE.md

여전사(캐피탈사)·은행·보험사·상호금융 PF 요구금리 사이트(은행 이하는 시범). GitHub `goldsohnmin-alt/Capital-pf-rate`(대문자 C, Pages 주소도 대소문자 구분), Pages는 `main` 브랜치 루트.
2026-12-11 daily-site(`C:\dev\daily-site`, 일일 금융지표)의 `docs/pf/`에서 분리했다. 두 사이트는 별개로 관리한다.

## 파일
- `index.html` : 계산기 화면. `base.json`, `pool.json`, 그리고 daily-site의 `https://goldsohnmin-alt.github.io/Daily-/history.json`(같은 github.io 출처)을 읽는다.
- `base.json` : 2023-01~지난달 월말 여전채(AA+~BBB)·은행채(AAA·산금채·중금채, `b`)·국고·IRS·CD·CP·PF 단기물. `tools/build_pf_base.py`로 만든다.
- `pool.json` : PF 캐피탈 23개사(현대캐피탈 AA+ 포함)와 은행 13곳(`bk`=1, 은행 지표는 `C:\dev\rates_db\bank_metrics.py`), 보험사 20곳(`ins`=1)·상호금융 5개 업권(`coop`=1, `sector_metrics.py`. 새마을금고는 FISIS에 없어 신협 수치로 대체)의 이름·등급과 연도별 판관비율·대손비용률·자기자본비율·ROE(3년 평균), 조달비용률(k), 회사 가산(f)·그룹 목표 ROE(h). 금감원 FISIS 공시 재무. `C:\dev\rates_db\build_pool_json.py`로 만든다(f·h 표는 그 안에 손으로 넣음, 근거는 `data/METHOD.md`).
- `tools/` : `build_pf_base.py`, `fetch_yj_hist.py`·`fetch_yj_low.py`(KOFIA 월말 여전채)·`fetch_bank_hist.py`(KOFIA 월말 은행채, 둘 다 daily-site의 collectors_v6 사용), `make_monthly_xlsx.py`(검증용 월별 엑셀, 예전 단일값 방식).
- `data/` (커밋 안 함) : yj_hist*.csv, bk_hist.csv, irs_hist.csv(한국자금중개는 최근 3년만 주므로 지우지 말 것), METHOD.md(공개 페이지에서 뺀 근거 설명), pf_monthly.xlsx, research/(2026-12 보정에 쓴 딜·감사보고서 금리 관측치).

## 실행 (daily-site의 가상환경 사용)
```
C:\dev\daily-site\.venv\Scripts\python.exe C:\dev\capital_pf\tools\build_pf_base.py
C:\dev\daily-site\.venv\Scripts\python.exe -I C:\dev\rates_db\fisis_fetch.py      (FISIS_API_KEY 필요, 분기마다)
C:\dev\daily-site\.venv\Scripts\python.exe -I C:\dev\rates_db\build_capital_metrics.py
C:\dev\daily-site\.venv\Scripts\python.exe -I C:\dev\rates_db\bank_fetch.py      (은행 13곳 FISIS, 분기마다)
C:\dev\daily-site\.venv\Scripts\python.exe -I C:\dev\rates_db\sector_fetch.py    (보험 20곳·상호금융 표본 FISIS → sector.sqlite, 지표는 sector_metrics.py)
C:\dev\daily-site\.venv\Scripts\python.exe -I C:\dev\rates_db\build_pool_json.py
```

## 지켜야 할 것
- 저장소와 사이트는 Public이다. 민평 원자료(rates_db), 회사 내부 자료는 커밋하지 않는다. FISIS 공시 재무로 만든 회사별 수치는 이름과 함께 공개한다(2026-12-11 결정).
- 출처는 금감원 FISIS로 적는다(DART 아님).
- 공개 페이지 문구는 짧게. 긴 근거는 `data/METHOD.md`에만 둔다.
- 커밋 작성자: git config로 이름/메일을 바꾸지 않는다. 커밋 전 작성자 확인을 받는다.
