"""data/의 원자료와 가정으로 수식이 연결된 Excel 재무모델을 만든다.

흐름: Raw_Data(공시 단위 그대로) → Hist(억원 환산) → Base_Year(출발점) → Assumptions → Revenue, Costs, CAPEX_DA, NWC → DCF → Cases → Summary
추정 시트는 같은 행 구조의 케이스 블록 19개를 옆으로 나란히 두어 기본, 약세, 강세와 민감도를 동시에 계산한다.
"""
from __future__ import annotations
import datetime as dt
import json
from pathlib import Path
import pandas as pd
from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L

ROOT = Path(__file__).resolve().parents[1]
RAW = ROOT / "data" / "raw"
OUT = ROOT / "model" / "Vitzrocell_Financial_Model.xlsx"
A = json.loads((ROOT / "data" / "assumptions.json").read_text(encoding="utf-8"))
D = {f.stem: pd.read_csv(f) for f in RAW.glob("*.csv")}

FN = "맑은 고딕"
NAVY, GRID, HEAD, ACT, EST, KEY = "17365D", "D9DEE5", "E8EDF3", "E3E3E3", "FFF2CC", "FFFF99"
BLUE, GREEN, BLACK = "0000FF", "007A33", "1A1A1A"
N0, N1, N2 = '#,##0;(#,##0);"-"', '#,##0.0;(#,##0.0);"-"', '#,##0.00;(#,##0.00);"-"'
P1, P2, X1, DT = '0.0%;(0.0%);"-"', '0.00%;(0.00%);"-"', '0.0"배"', "yyyy-mm-dd"
thin = Side(style="thin", color=GRID)
wb = Workbook()
wb.remove(wb.active)


def sheet(name, title, sub, widths, tab=NAVY):
    ws = wb.create_sheet(name)
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = tab
    ws.column_dimensions["A"].width = 2
    for i, w in enumerate(widths, 2):
        ws.column_dimensions[L(i)].width = w
    ws["B1"] = title
    ws["B1"].font = Font(name=FN, size=14, bold=True, color=NAVY)
    ws["B2"] = sub
    ws["B2"].font = Font(name=FN, size=9, color="666666")
    ws.row_dimensions[1].height = 24
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    return ws


def put(ws, ref, v, fmt=None, kind=None, bold=False, fill=None, align=None, wrap=False, size=10, left=False):
    c = ws[ref]
    c.value = v
    if kind is None and isinstance(v, str) and v.startswith("="):
        kind = "link" if "!" in v else "calc"
    c.font = Font(name=FN, size=size, bold=bold, color={"input": BLUE, "link": GREEN}.get(kind, BLACK))
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = PatternFill("solid", fgColor=fill)
    c.alignment = Alignment(horizontal=align or ("right" if fmt else "left"), vertical="center", wrap_text=wrap)
    c.border = Border(bottom=thin, left=Side(style="medium", color=NAVY) if left else None)
    return c


def head(ws, row, labels, start=2, fills=None):
    for i, x in enumerate(labels):
        c = ws.cell(row, start + i, x)
        c.font = Font(name=FN, size=10, bold=True, color=NAVY)
        c.fill = PatternFill("solid", fgColor=(fills[i] if fills else HEAD))
        c.alignment = Alignment(horizontal="left" if i == 0 and start == 2 else "center", vertical="center", wrap_text=True)
        c.border = Border(top=Side(style="medium", color=NAVY), bottom=Side(style="thin", color=NAVY))


def section(ws, row, text):
    c = ws.cell(row, 2, text)
    c.font = Font(name=FN, size=11, bold=True, color=NAVY)
    ws.row_dimensions[row].height = 21


def note(ws, ref, text):
    ws[ref] = text
    ws[ref].font = Font(name=FN, size=9, color="666666")
    ws[ref].alignment = Alignment(horizontal="left", vertical="center")


SUM = sheet("Summary", "비츠로셀 (082920 KQ) 재무모델", "작성 임민하 | 단위 억원, 별도 표기 제외", [32, 12, 12, 12, 12, 12, 12, 12, 12, 12])
CS = sheet("Cases", "시나리오와 민감도", "행마다 조건을 바꾼 결과를 모델 전체로 다시 계산. 파란 글씨를 바꾸면 모든 시트가 갱신되며, 마지막 행은 사용자 지정용", [36, 9, 11, 11, 11, 11, 10, 12, 11, 12, 11, 12, 12, 12])
AS = sheet("Assumptions", "주요 가정", "모든 가정은 이 시트의 셀 하나에서 관리. 노란 배경은 가치 영향이 큰 가정", [34, 9, 13, 20, 70, 3] + [2] + [9] * 15)
RV = sheet("Revenue", "매출 추정", "제품별 고정환율 매출에 환율을 곱해 원화 매출 계산. 기본 케이스는 H~O열, 약세 Q~X열, 강세 Z~AG열, 민감도는 접힌 열", [34, 9, 46, 10, 10, 2], "2E75B6")
CO = sheet("Costs", "비용과 이익 추정", "비용의 성격별 공시를 출발점으로 재료비, 변동비, 인건비, 고정성 경비를 따로 추정", [34, 9, 46, 10, 10, 2], "2E75B6")
CX = sheet("CAPEX_DA", "CAPEX와 상각비 추정", "기존 자산은 분류별 잔액 소진, 신규 자산은 내용연수 정액법 (취득 연도 반기 상각)", [34, 9, 46, 10, 10, 2], "2E75B6")
NW = sheet("NWC", "운전자본 추정", "계정별 회전일로 연말 잔액 추정", [34, 9, 46, 10, 10, 2], "2E75B6")
DC = sheet("DCF", "DCF와 주주가치", "평가기준일부터 날짜 기준으로 할인. 9월 말 순금융자산은 평가기준일까지 이월", [34, 9, 46, 10, 10, 2], "2E75B6")
NB = sheet("NewBiz", "신사업 투자 검토", "투자를 실행한 경우와 하지 않은 경우의 차이로 손익분기 매출 계산. 이미 집행한 금액은 두 경우 모두 제외", [44, 13, 13, 13, 13, 13, 13, 13, 50], "2E75B6")
WA = sheet("WACC", "할인율", "계산은 반올림 전 값, 표시만 반올림", [36, 13, 13, 13, 13, 13, 13, 50], "2E75B6")
CP = sheet("Comps", "상대가치와 거래사례", "비교기업 주가는 12월 18~22일로 통일. 재무정보는 각 사 최근 12개월", [30, 11, 26, 12, 11, 12, 11, 12, 12, 12, 11, 11, 11, 11, 11, 11, 11], "2E75B6")
ES = sheet("Estimates", "외부 전망과 비교", "회사 가이던스, 증권사 추정, 이 모델의 차이를 사업, 환율, 비용으로 분해", [38, 13, 13, 13, 13, 13, 13, 56], "2E75B6")
BY = sheet("Base_Year", "추정 출발점", "2026년 1~9월 공시 수치에서 환노출, Innova, 원가 구조, 회전일을 계산", [46, 14, 14, 14, 14, 14, 60], "7F7F7F")
HI = sheet("Hist", "과거 재무", "Raw_Data를 억원으로 환산", [36, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 30], "7F7F7F")
RD = sheet("Raw_Data", "원자료", "공시와 시장 데이터를 원래 단위 그대로 입력. 환산은 Hist와 Base_Year에서만 수행", [26, 40, 18, 18, 18, 18, 18, 18, 18, 18, 18, 14, 14, 14, 14, 14, 14, 14, 14, 14, 12], "7F7F7F")
SR = sheet("Sources", "출처", "번호는 다른 시트와 보고서의 출처 표기와 같음", [8, 28, 46, 14, 18, 62, 60], "7F7F7F")
CL = sheet("Change_Log", "이전 버전과의 차이", "2026년 12월 23일 1차 모델 21,155원에서 이번 모델까지. 값은 두 모델을 단계별로 다시 계산한 기록 (src/bridge.py)", [46, 14, 14, 70], "7F7F7F")
CK = sheet("Checks", "검증", "차이가 허용 범위 안이면 통과", [60, 16, 16, 14, 10, 50], "C00000")

# ------------------------------------------------------------------ Raw_Data
RAWREF = {}
TITLES = dict(dart_3q26="연결 손익과 주석 (원)", balance_3q26="연결 재무상태표와 주석 (원)", cost_nature="비용의 성격별 분류 (천원)", ppe="유형자산 변동, 2026년 1~9월 (천원)", facts="그 밖의 공시 수치 (원래 단위)",
              product_sales="제품별 매출 (백만원)", quarterly="분기 손익 (백만원), 평균 환율", annual="연간 재무 (백만원)", fx="환율 (원)", external="그 밖의 외부 수치", brokers="외부 전망 (억원, 원)", ibk_segments="IBK투자증권 사업별 매출 추정 (억원)", peers="비교기업 (현지통화 백만)")
section(RD, 4, "단위 환산 계수")
for r, (k, v, t) in enumerate((("won", 1e8, "원 → 억원"), ("cheon", 1e5, "천원 → 억원"), ("mil", 100, "백만원 → 억원")), 5):
    put(RD, f"B{r}", t)
    put(RD, f"C{r}", v, "#,##0", "input")
    RAWREF[("unit", k, "v")] = f"Raw_Data!$C${r}"
row = 9
for name, title in TITLES.items():
    df = D[name]
    section(RD, row, title)
    head(RD, row + 1, list(df.columns))
    kc = df.columns[0] if name not in ("product_sales", "peers", "brokers") else {"product_sales": "product", "peers": "ticker", "brokers": None}[name]
    for i, rec in enumerate(df.to_dict("records")):
        rr = row + 2 + i
        for j, col in enumerate(df.columns):
            v = rec[col]
            if pd.isna(v):
                v = None
            num = isinstance(v, (int, float))
            put(RD, f"{L(2 + j)}{rr}", v, ("#,##0.####" if num and abs(v) < 1000 else "#,##0.##") if num else None, "input" if num else None, size=9)
            RAWREF[(name, rec[kc] if kc else i, col)] = f"Raw_Data!${L(2 + j)}${rr}"
    row += len(df) + 4
RD.freeze_panes = "D4"


def raw(t, k, c, unit=None):
    r = RAWREF[(t, k, c)]
    return f"{r}/{RAWREF[('unit', unit, 'v')]}" if unit else r


ext = lambda k: "=" + raw("external", k, "value")

# ------------------------------------------------------------------ Sources
head(SR, 4, ["번호", "제공자", "문서", "날짜", "성격", "주소", "사용 항목"])
for i, r in enumerate(D["sources"].itertuples(index=False), 5):
    for j, v in enumerate(r):
        put(SR, f"{L(2 + j)}{i}", "" if pd.isna(v) else v, wrap=j in (2, 6), size=9)
    SR[f"G{i}"].hyperlink = r.url
    SR[f"G{i}"].font = Font(name=FN, size=9, color="1F5FAE", underline="single")
SR.freeze_panes = "B5"

# ------------------------------------------------------------------ Hist
H = {}
section(HI, 4, "1. 연간 (연결)")
fy = ["fy2021", "fy2022", "fy2023", "fy2024", "fy2025"]
head(HI, 5, ["억원", "2021A", "2022A", "2023A", "2024A", "2025A"], fills=[HEAD] + [ACT] * 5)
r = 6
for k, lab in (("revenue", "매출"), ("gross_profit", "매출총이익"), ("operating_income", "영업이익"), ("net_income", "순이익"), ("da", "감가상각비와 무형자산상각비"), ("cfo", "영업활동현금흐름"), ("capex", "CAPEX (유무형자산 취득)"), ("dividends", "배당금 지급"), ("equity", "자본총계")):
    put(HI, f"B{r}", lab)
    for j, f in enumerate(fy):
        put(HI, f"{L(3 + j)}{r}", "=" + raw("annual", k, f, "mil"), N0)
    H[k] = r
    r += 1
for k, lab, f in (("opm", "영업이익률", "={c}%d/{c}%d" % (H["operating_income"], H["revenue"])), ("gpm", "매출총이익률", "={c}%d/{c}%d" % (H["gross_profit"], H["revenue"])),
                  ("cxr", "CAPEX / 매출", "={c}%d/{c}%d" % (H["capex"], H["revenue"])), ("fcf", "잉여현금흐름 (CFO - CAPEX)", "={c}%d-{c}%d" % (H["cfo"], H["capex"]))):
    put(HI, f"B{r}", lab)
    for j in range(5):
        put(HI, f"{L(3 + j)}{r}", f.format(c=L(3 + j)), N0 if k == "fcf" else P1)
    H[k] = r
    r += 1
put(HI, f"B{r}", "5년 합계 CAPEX / 매출")
put(HI, f"C{r}", f"=SUM(C{H['capex']}:G{H['capex']})/SUM(C{H['revenue']}:G{H['revenue']})", P2, bold=True)
H["maint"] = r
r += 2
section(HI, r, "2. 손익 (연결)")
r += 1
head(HI, r, ["억원", "3Q26", "3Q25", "증가율", "2026년 1~9월", "2025년 1~9월", "증가율", "최근 12개월"], fills=[HEAD, ACT, ACT, HEAD, ACT, ACT, HEAD, ACT])
r += 1
for k, lab in (("revenue", "매출"), ("cogs", "매출원가"), ("gross_profit", "매출총이익"), ("sga", "판매비와관리비"), ("operating_income", "영업이익"), ("nonop", "영업외손익"), ("pretax", "세전이익"), ("tax", "법인세"), ("net_income", "순이익"),
               ("cfo", "영업활동현금흐름"), ("capex", "유형자산 취득")):
    put(HI, f"B{r}", lab)
    only9 = k in ("cfo", "capex")
    if not only9:
        put(HI, f"C{r}", "=" + raw("dart_3q26", k, "q3_2026", "won"), N1)
        put(HI, f"D{r}", "=" + raw("dart_3q26", k, "q3_2025", "won"), N1)
    put(HI, f"F{r}", "=" + raw("dart_3q26", k, "m9_2026", "won"), N1)
    put(HI, f"G{r}", "=" + raw("dart_3q26", k, "m9_2025", "won"), N1)
    if k not in ("nonop", "tax"):
        if not only9:
            put(HI, f"E{r}", f"=C{r}/D{r}-1", P1)
        put(HI, f"H{r}", f"=F{r}/G{r}-1", P1)
    ann = {"revenue": "revenue", "gross_profit": "gross_profit", "operating_income": "operating_income", "net_income": "net_income", "cfo": "cfo", "capex": "capex"}.get(k)
    if ann:
        put(HI, f"I{r}", f"=G{H[ann]}-G{r}+F{r}", N0)
    H["i_" + k] = r
    r += 1
put(HI, f"I{H['i_cogs']}", f"=I{H['i_revenue']}-I{H['i_gross_profit']}", N0)
put(HI, f"B{r}", "영업이익률")
for c in "CDFGI":
    put(HI, f"{c}{r}", f"={c}{H['i_operating_income']}/{c}{H['i_revenue']}", P1)
H["i_opm"] = r
r += 1
put(HI, f"B{r}", "EBITDA (최근 12개월)")
put(HI, f"I{r}", f"=I{H['i_operating_income']}+G{H['da']}+(" + raw("dart_3q26", "depreciation", "m9_2026") + "+" + raw("dart_3q26", "amortization", "m9_2026") + "-" + raw("dart_3q26", "depreciation", "m9_2025") + "-" + raw("dart_3q26", "amortization", "m9_2025") + ")/" + RAWREF[("unit", "won", "v")], N0)
H["ttm_ebitda"] = r
r += 2
section(HI, r, "3. 3Q26 영업외손익 분해")
r += 1
head(HI, r, ["억원", "3Q26", "계산"])
r += 1
q3 = lambda *ks: "(" + "+".join(("-" if s < 0 else "") + raw("dart_3q26", k, "q3_2026") for k, s in ks) + ")/" + RAWREF[("unit", "won", "v")]
for k, lab, f, t in (("no_val", "금융자산 평가손익", q3(("fvtpl_val_gain", 1), ("fvtpl_val_loss", -1)), "주석 30"), ("no_real", "금융자산 실현손익", q3(("fvtpl_gain", 1), ("fvtpl_loss", -1)), "주석 30"), ("no_int", "순이자", q3(("interest_income", 1), ("interest_expense", -1)), "주석 30"),
                     ("no_fx", "외환손익", q3(("fx_gain", 1), ("fx_trans_gain", 1), ("fx_loss", -1), ("fx_trans_loss", -1)), "주석 31"), ("no_fire", "화재손실", q3(("fire_loss", -1)), "주석 31"), ("no_oth", "기타 (기부금 등)", q3(("misc", 1), ("donation", -1), ("disposal", 1)), "주석 31")):
    put(HI, f"B{r}", lab)
    put(HI, f"C{r}", "=" + f, N1)
    note(HI, f"D{r}", t)
    H[k] = r
    r += 1
put(HI, f"B{r}", "합계", bold=True)
put(HI, f"C{r}", f"=SUM(C{H['no_val']}:C{H['no_oth']})", N1, bold=True)
H["no_sum"] = r
r += 1
usdnet = "(" + raw("facts", "usd_cash", "value") + "+" + raw("facts", "usd_fin", "value") + "+" + raw("facts", "usd_ar", "value") + "-" + raw("facts", "usd_ap", "value") + ")"
put(HI, f"B{r}", "달러 순자산 (2025년 말, 백만 달러)")
put(HI, f"C{r}", f"={usdnet}/1000000", N1)
note(HI, f"D{r}", "사업보고서 주석 5. 9월 말 통화별 잔액은 공시되지 않음")
H["usd_net"] = r
r += 1
put(HI, f"B{r}", "3분기 말 환율 변화 (원)")
put(HI, f"C{r}", "=" + raw("fx", "usd_sep", "value") + "-" + raw("fx", "usd_jun", "value"), N1)
H["fx_chg"] = r
r += 1
put(HI, f"B{r}", "달러 순자산 환산손실 추정")
put(HI, f"C{r}", f"=C{r-2}*C{r-1}/100", N1, bold=True)
note(HI, f"D{r}", "2025년 말 잔액이 유지됐다는 가정. 평가손익과 외환손익 합계와 비교")
H["fx_est"] = r
r += 1
put(HI, f"B{r}", "평가손익과 외환손익 합계 (공시)")
put(HI, f"C{r}", f"=C{H['no_val']}+C{H['no_fx']}", N1)
H["fx_act"] = r
r += 2
section(HI, r, "4. 분기 손익")
r += 1
qs = list(D["quarterly"].quarter)
head(HI, r, ["억원"] + qs, fills=[HEAD] + [ACT] * len(qs))
r += 1
for k, lab, col in (("q_rev", "매출", "revenue"), ("q_cogs", "매출원가", "cogs"), ("q_op", "영업이익", "operating_income"), ("q_ni", "순이익", "net_income")):
    put(HI, f"B{r}", lab)
    for j, q in enumerate(qs):
        put(HI, f"{L(3 + j)}{r}", "=" + raw("quarterly", q, col, "mil"), N0)
    H[k] = r
    r += 1
for k, lab, f, fm, st in (("q_gpm", "매출총이익률", "=1-{c}%d/{c}%d" % (H["q_cogs"], H["q_rev"]), P1, 0), ("q_opm", "영업이익률", "={c}%d/{c}%d" % (H["q_op"], H["q_rev"]), P1, 0), ("q_yoy", "매출 증가율 (전년 동기)", "={c}%d/{p}%d-1" % (H["q_rev"], H["q_rev"]), P1, 4)):
    put(HI, f"B{r}", lab)
    for j in range(st, len(qs)):
        put(HI, f"{L(3 + j)}{r}", f.format(c=L(3 + j), p=L(3 + j - 4) if j >= 4 else ""), fm)
    H[k] = r
    r += 1
put(HI, f"B{r}", "평균 환율 (원)")
for j, q in enumerate(qs):
    if not pd.isna(D["quarterly"].fx_avg[j]):
        put(HI, f"{L(3 + j)}{r}", "=" + raw("quarterly", q, "fx_avg"), N0)
H["q_fx"] = r
r += 2
section(HI, r, "5. 재무상태표 주요 항목")
r += 1
head(HI, r, ["억원", "2026.09", "2025.12", "증감"], fills=[HEAD, ACT, ACT, HEAD])
r += 1
for k, lab in (("cash", "현금및현금성자산"), ("st_fin", "단기금융상품"), ("lt_fin", "장기금융상품"), ("receivables", "매출채권 및 기타채권"), ("inventory", "재고자산"), ("advances", "선급금"), ("payables", "매입채무 및 기타채무"), ("st_debt", "단기차입금"), ("lease_st", "유동 리스부채"), ("lease_lt", "장기 리스부채"), ("pension", "순확정급여부채"), ("equity", "자본총계")):
    put(HI, f"B{r}", lab)
    put(HI, f"C{r}", "=" + raw("balance_3q26", k, "sep_2026", "won"), N1)
    put(HI, f"D{r}", "=" + raw("balance_3q26", k, "dec_2025", "won"), N1)
    put(HI, f"E{r}", f"=C{r}-D{r}", N1)
    H["b_" + k] = r
    r += 1
r += 1
section(HI, r, "6. 비용의 성격별 분류")
r += 1
cc = ["fy2024", "fy2025", "m9_2025", "m9_2026", "q3_2025", "q3_2026"]
head(HI, r, ["억원", "2024A", "2025A", "2025년 1~9월", "2026년 1~9월", "3Q25", "3Q26"], fills=[HEAD] + [ACT] * 6)
r += 1
for rec in D["cost_nature"].itertuples(index=False):
    put(HI, f"B{r}", rec.item, bold=rec.key == "total")
    for j, c in enumerate(cc):
        put(HI, f"{L(3 + j)}{r}", "=" + raw("cost_nature", rec.key, c, "cheon"), N1, bold=rec.key == "total")
    H["n_" + rec.key] = r
    r += 1
put(HI, f"B{r}", "매출 (같은 기간)")
for c, f in zip("CDEFGH", (f"=F{H['revenue']}", f"=G{H['revenue']}", f"=G{H['i_revenue']}", f"=F{H['i_revenue']}", f"=D{H['i_revenue']}", f"=C{H['i_revenue']}")):
    put(HI, f"{c}{r}", f, N1)
H["n_rev"] = r
r += 1
nn = lambda *ks: "(" + "+".join("{c}%d" % H["n_" + k] for k in ks) + ")/{c}%d" % H["n_rev"]
for k, lab, f in (("r_mat", "재료비와 상품원가 / 매출", nn("goods", "raw", "invchg")), ("r_lab", "인건비 / 매출 (복리후생비 포함)", nn("labor", "welfare")), ("r_var", "외주비와 전력비 / 매출", nn("outsource", "power")), ("r_da", "상각비 / 매출", nn("dep", "amort"))):
    put(HI, f"B{r}", lab)
    for c in "CDEFGH":
        put(HI, f"{c}{r}", "=" + f.format(c=c), P1)
    H[k] = r
    r += 1
HI.freeze_panes = "C4"
h = lambda k, c="F": f"Hist!${c}${H[k]}"

# ------------------------------------------------------------------ Assumptions
CM, AY = {}, {}
section(AS, 4, "1. 공통 가정")
head(AS, 5, ["항목", "단위", "값", "구분", "근거"])
KEYS = {"umat", "dio", "tg", "rf", "mrp", "beta_raw", "usd_share", "ronic"}
FMT = {"%": P1, "원": N0, "억원": N0, "일": N1, "배": N2, "년": N0, "분기": N0, "%p": P1}
r = 6
CALC = {}
for k, v in A["common"].items():
    CM[k] = f"Assumptions!$D${r}"
    put(AS, f"B{r}", v["label"], bold=k in KEYS)
    put(AS, f"C{r}", v["unit"], align="center")
    val, fm = v["value"], FMT[v["unit"]]
    if k.endswith("_date"):
        val, fm = dt.date.fromisoformat(val), DT
    if k in ("rf", "mrp", "maint"):
        fm = P2
    if val == "calc":
        CALC[k] = r
    else:
        put(AS, f"D{r}", val, fm, "input", fill=KEY if k in KEYS else None)
    put(AS, f"E{r}", v["kind"], align="center", size=9)
    put(AS, f"F{r}", v["why"], wrap=True, size=9)
    AS.row_dimensions[r].height = 26 if len(v["why"]) > 52 else 16
    r += 1
r += 1
section(AS, r, "2. 연도별 가정 (시나리오별)")
r += 1
for i, (t, s) in enumerate((("기본", 9), ("약세", 14), ("강세", 19))):
    head(AS, r, [t + " " + y for y in A["years"]], start=s, fills=[EST] * 5)
head(AS, r, ["항목", "단위", "", "구분", "근거"])
r += 1
fxr = A["case_scalar"]["fx"]
for k, v in {**{"fx": fxr}, **A["yearly"]}.items():
    AY[k] = r
    put(AS, f"B{r}", v["label"], bold=k == "fx")
    put(AS, f"C{r}", v["unit"], align="center")
    put(AS, f"E{r}", v["kind"], align="center", size=9)
    put(AS, f"F{r}", v["why"], wrap=True, size=9)
    AS.row_dimensions[r].height = 28
    for cse, s in (("base", 9), ("bear", 14), ("bull", 19)):
        for j in range(5):
            x = v[cse] if k == "fx" else v[cse][j]
            put(AS, f"{L(s + j)}{r}", x, FMT[v["unit"]], "input", fill=KEY if k == "fx" else None)
    r += 1
AS.freeze_panes = "C4"

# ------------------------------------------------------------------ Base_Year
B = {}
head(BY, 4, ["환율과 환노출", "값", "", "", "", "", "계산과 근거"])
r = 5


def by(k, lab, f, fm, why, bold=False):
    global r
    put(BY, f"B{r}", lab, bold=bold)
    put(BY, f"C{r}", f, fm, bold=bold)
    put(BY, f"H{r}", why, size=9, wrap=len(why) > 46)
    B[k] = f"Base_Year!$C${r}"
    r += 1


fxv = lambda k: raw("fx", k, "value")
fct = lambda k, u=None: raw("facts", k, "value", u)
loc = lambda s: s.replace("Base_Year!", "")
by("fx9", "원달러 평균, 2026년 1~9월", f"=AVERAGE({fxv('usd_1q26')},{fxv('usd_2q26')},{fxv('usd_3q26')})", N1, "분기 평균 3개의 평균 (M3)")
by("cad25", "원캐나다달러, 2025년 말", f"={fct('cash_cad_krw')}*1000/{fct('cash_cad')}", N1, "사업보고서의 캐나다달러 현금 원화환산액 ÷ 외화금액 (D5)")
by("cad_am", "고객관계 9개월 상각액 (백만 캐나다달러)", f"={fct('cust_open')}*1000/{loc(B['cad25'])}/4.75*0.75/1000000", N2, "내용연수 5년, 2025년 10월 1일 취득이므로 잔여 4.75년 (D1, D5)")
by("cad9", "원캐나다달러 평균, 2026년 1~9월", f"={fct('cust_amort')}/1000/{loc(B['cad_am'])}", N1, "공시된 원화 상각액 ÷ 캐나다달러 상각액. 평균환율이 직접 공시되지 않아 역산")
by("cad_x", "캐나다달러 / 미국달러", f"={fxv('cad_spot')}/{fxv('usd_spot')}", '0.0000', "12월 22일 환율. 2027년 이후 두 통화 비율 유지 (M2, M11)")
by("ar_usd", "외화 매출채권 중 달러 비중", f"={fct('ar_usd_krw')}/({fct('ar_usd_krw')}+{fct('ar_cad_krw')}+{fct('ar_eur_krw')}+{fct('ar_rub_krw')})", P1, "2025년 말. 수출 중 달러 비중 90% 가정의 교차확인 (D5)")
by("umat", "매입채무 중 달러 비중", f"={fct('ap_usd_krw')}/{fct('ap_total')}", P1, "2025년 말. 재료비 환율 연동 비율의 대용치 (D1, D5)")
by("fx10", "달러 10% 변동 시 세전손익 (금융자산과 부채)", f"={fct('fx10_usd', 'cheon')}", N1, "회사 공시 민감도. 영업손익 영향은 별도 (D5)")
r += 1
head(BY, r, ["제품군 (억원)", "2025A", "1~9월 2025", "1~9월 2026", "4Q25", "달러 비중", "계산과 근거"])
r += 1
GR = {"bobbin": ("스마트미터 (Bobbin)", ["BOBBIN전지"]), "high_temp": ("고온전지", ["고온전지"]), "wound": ("Wound (국내 군용)", ["WOUND전지"]), "ampoule": ("앰플전지", ["앰플전지"]), "thermal": ("열전지 (관계사 상품)", ["열전지"]), "other": ("EDLC, CR 등", ["EDLC", "CR전지", "리튬이온전지", "기타매출"]), "service": ("운송 및 용역", ["운송매출", "임대매출", "용역매출"])}
GB, g0 = {}, r
sm = lambda items, c: "(" + "+".join(raw("product_sales", x, c) for x in items) + ")/" + RAWREF[("unit", "mil", "v")]
for g, (lab, items) in GR.items():
    put(BY, f"B{r}", lab)
    put(BY, f"C{r}", "=" + sm(items, "fy2025"), N1)
    put(BY, f"E{r}", "=" + sm(items, "m9_2026"), N1)
    if g in ("bobbin", "high_temp", "wound", "service"):
        put(BY, f"D{r}", "=" + sm(items, "m9_2025"), N1)
        put(BY, f"F{r}", f"=C{r}-D{r}", N1)
    else:
        note(BY, f"H{r}", "2025년 1~9월은 방산 및 기타 합계만 공시. 4Q25는 2025년 연간 비중으로 배분")
    put(BY, f"G{r}", "=" + sm(items, "m9_2026_export") + f"/E{r}*{CM['usd_share']}", P1)
    GB[g] = r
    r += 1
put(BY, f"B{r}", "방산 및 기타 합계 (앰플, 열전지, EDLC 등)")
put(BY, f"C{r}", f"=SUM(C{GB['ampoule']}:C{GB['other']})", N1)
put(BY, f"D{r}", "=" + raw("product_sales", "방산 및 기타 제품 (제품 기타 + 상품)", "m9_2025", "mil"), N1)
put(BY, f"E{r}", f"=SUM(E{GB['ampoule']}:E{GB['other']})", N1)
put(BY, f"F{r}", f"=C{r}-D{r}", N1)
de = r
for g in ("ampoule", "thermal", "other"):
    put(BY, f"F{GB[g]}", f"=F${de}*C{GB[g]}/C${de}", N1)
r += 1
put(BY, f"B{r}", "별도 매출 합계", bold=True)
for c in "CEF":
    put(BY, f"{c}{r}", f"=SUM({c}{g0}:{c}{GB['service']})", N1, bold=True)
put(BY, f"D{r}", f"=D{GB['bobbin']}+D{GB['high_temp']}+D{GB['wound']}+D{GB['service']}+D{de}", N1, bold=True)
put(BY, f"G{r}", f"=SUMPRODUCT(E{g0}:E{GB['service']},G{g0}:G{GB['service']})/E{r}", P1, bold=True)
note(BY, f"H{r}", "달러 비중 = 수출 비중 × 수출 중 달러 거래 90%")
GT = r
r += 1
put(BY, f"B{r}", "Bobbin 고정환율 성장률, 1~9월")
put(BY, f"C{r}", f"=E{GB['bobbin']}/(D{GB['bobbin']}*(1+G{GB['bobbin']}*({loc(B['fx9'])}/{fxv('usd_9m25')}-1)))-1", P1)
note(BY, f"H{r}", "환율 상승분을 뺀 성장률")
B["cc_bobbin"] = f"Base_Year!$C${r}"
r += 1
put(BY, f"B{r}", "고온전지 고정환율 성장률, 1~9월")
put(BY, f"C{r}", f"=E{GB['high_temp']}/(D{GB['high_temp']}*(1+G{GB['high_temp']}*({loc(B['fx9'])}/{fxv('usd_9m25')}-1)))-1", P1)
B["cc_high"] = f"Base_Year!$C${r}"
r += 1
put(BY, f"B{r}", "별도 매출 고정환율 성장률, 1~9월")
put(BY, f"C{r}", f"=E{GT}/(D{GT}*(1+G{GT}*({loc(B['fx9'])}/{fxv('usd_9m25')}-1)))-1", P1)
note(BY, f"H{r}", "Innova 인수 효과와 환율 효과를 뺀 성장률")
B["cc_all"] = f"Base_Year!$C${r}"
r += 1
for k, lab, f, fm, t in (("gd_org", "매출 증가 기여: 물량과 신제품 (별도, 고정환율)", f"=D{GT}*{loc(B['cc_all'])}/{h('i_revenue','G')}", P1, "2025년 1~9월 매출 대비"), ("gd_fx", "매출 증가 기여: 환율", f"=(E{GT}-D{GT}*(1+{loc(B['cc_all'])}))/{h('i_revenue','G')}", P1, "별도 매출 증가 중 환율분"), ("gd_inn", "매출 증가 기여: Innova와 해외법인", f"=({h('i_revenue')}-{h('i_revenue','G')}-(E{GT}-D{GT}))/{h('i_revenue','G')}", P1, "인수 효과. 연결 제거 반영"),
                         ("gm_goods", "상품 매출총이익률 (열전지 등 매입 상품)", f"=1-{h('n_goods')}/({fct('goods_sales_9m26')}/{RAWREF[('unit','cheon','v')]})", P1, "상품매출과 상품원가 (연결 주석 27, 29)"),
                         ("gm_prod", "제품 매출총이익률 (자체 생산과 용역)", f"=1-({h('i_cogs')}-{h('n_goods')})/({h('i_revenue')}-{fct('goods_sales_9m26')}/{RAWREF[('unit','cheon','v')]})", P1, "연결 매출과 매출원가에서 상품을 뺀 값")):
    put(BY, f"B{r}", lab)
    put(BY, f"C{r}", f, fm)
    note(BY, f"H{r}", t)
    B[k] = f"Base_Year!$C${r}"
    r += 1
r += 1
head(BY, r, ["Innova", "값", "", "", "", "", "계산과 근거"])
r += 1
by("inn9", "매출, 2026년 1~9월", "=" + raw("dart_3q26", "innova_revenue", "m9_2026", "won"), N1, "연결 주석 1, 4 (D1)")
by("inn9c", "매출 (백만 캐나다달러)", f"={loc(B['inn9'])}*100/{loc(B['cad9'])}", N2, "평균환율로 환산")
by("inn_nr", "순이익 / 영업이익, 2025년", "=" + raw("balance_3q26", "innova_ni_2025", "dec_2025") + "/" + raw("balance_3q26", "innova_op_2025", "dec_2025"), P1, "D1")
by("m_inn9", "영업이익률, 2026년 1~9월 (환산)", "=" + raw("balance_3q26", "innova_ni_9m26", "sep_2026", "won") + f"/{loc(B['inn_nr'])}/{loc(B['inn9'])}", P1, "순이익 42.1억원을 2025년 비율로 환산. 감가상각비가 공시되지 않아 상각 전 이익률로 사용(보수적)")
by("elim", "연결 제거 / Innova 매출", f"=({h('i_revenue')}-E{GT}-{loc(B['inn9'])})/{loc(B['inn9'])}", P1, "비츠로셀이 Innova와 미국법인에 판 전지의 중복 제거")
by("ppa9", "인수 무형자산 상각비, 9개월", f"=({fct('cust_amort')}+{fct('tech_amort')})/{RAWREF[('unit','cheon','v')]}", N1, "고객관계와 기술가치 (연결 주석 17). 기존 상각비와 구분해 중복 가산을 막음")
by("ppa_left", "인수 무형자산 잔액, 9월 말", f"=({fct('cust_close')}+{fct('tech_close')})/{RAWREF[('unit','cheon','v')]}", N1, "2030년 9월까지 정액 상각")
by("oth_am9", "그 밖의 무형자산상각비, 9개월", f"={h('n_amort')}-{loc(B['ppa9'])}", N1, "소프트웨어 등. 같은 금액을 재투자한다고 가정")
r += 1
head(BY, r, ["원가 구조, 2026년 1~9월 (억원)", "연결 공시", "Innova 배분", "기존 사업", "매출 대비", "", "계산과 근거"])
r += 1
c0 = r
CB = {}
put(BY, f"B{r}", "상품 원가율")
put(BY, f"C{r}", f"={h('n_goods')}/({fct('goods_sales_9m26')}/{RAWREF[('unit','cheon','v')]})", P1)
put(BY, f"H{r}", "상품원가 ÷ 상품매출. 2025년 1~9월도 87.9%로 비슷해 환율과 무관하게 유지", size=9, wrap=True)
B["gr"] = f"Base_Year!$C${r}"
r += 1
put(BY, f"B{r}", "열전지 원가 (관계사 매입)")
put(BY, f"C{r}", f"=E{GB['thermal']}*C{r-1}", N1)
put(BY, f"E{r}", f"=C{r}", N1)
note(BY, f"H{r}", "열전지는 비츠로밀텍 제품을 사서 판매 (N14)")
th = r
r += 1
rows = [("mat", "재료비 (재고 변동 반영, 열전지 제외)", f"={h('n_raw')}+{h('n_invchg')}+{h('n_goods')}-C{th}", "물량 비례. 71%가 달러에 연동"),
        ("lab", "인건비 (일회성 퇴직금 제외)", f"={h('n_labor')}-{CM['severance']}", "임금 상승률과 인원 탄력성"),
        ("var", "외주비와 전력비", f"={h('n_outsource')}+{h('n_power')}", "물량 비례"),
        ("ex", "수출제비용", f"={h('n_exportcost')}", "원화 매출 비례"),
        ("fix", "고정성 경비 (수수료, 연구개발, 수선 등)", f"={h('n_fees')}+{h('n_other')}", "물가와 물량 절반 연동")]
p0 = r
pe = r + len(rows)
for k, lab, f, why in rows:
    put(BY, f"B{r}", lab)
    put(BY, f"C{r}", f, N1)
    put(BY, f"D{r}", f"=C{r}/C${pe}*D${pe}", N1)
    put(BY, f"E{r}", f"=C{r}-D{r}", N1)
    note(BY, f"H{r}", why)
    CB[k] = f"Base_Year!$E${r}"
    B["raw_" + k] = f"Base_Year!$C${r}"
    r += 1
put(BY, f"B{r}", "소계", bold=True)
put(BY, f"C{r}", f"=SUM(C{p0}:C{r-1})", N1, bold=True)
put(BY, f"D{r}", f"={loc(B['inn9'])}*(1-{loc(B['m_inn9'])})", N1, bold=True)
put(BY, f"E{r}", f"=C{r}-D{r}", N1, bold=True)
put(BY, f"H{r}", "Innova 비용 내역은 공시되지 않아 총액을 항목별 비중대로 나눔. 연결 이익에는 영향 없음", size=9, wrap=True)
B["pool"] = f"Base_Year!$C${r}"
r += 1
for lab, f in (("감가상각비", f"={h('n_dep')}"), ("인수 무형자산 상각비", f"={loc(B['ppa9'])}"), ("그 밖의 무형자산상각비", f"={loc(B['oth_am9'])}"), ("일회성 퇴직금", f"={CM['severance']}")):
    put(BY, f"B{r}", lab)
    put(BY, f"C{r}", f, N1)
    r += 1
put(BY, f"B{r}", "합계 = 매출원가 + 판매비와관리비", bold=True)
put(BY, f"C{r}", f"=C{th}+C{pe}+SUM(C{pe+1}:C{r-1})", N1, bold=True)
B["cost_tot"] = f"Base_Year!$C${r}"
r += 1
for x in range(th, pe + 1):
    put(BY, f"F{x}", f"=E{x}/({h('i_revenue')}-{loc(B['inn9'])})", P1)
r += 1
head(BY, r, ["판관비 배분과 회전일", "값", "", "", "", "", "계산과 근거"])
r += 1
ck = RAWREF[("unit", "cheon", "v")]
by("sg_lab", "인건비 중 판관비 비중", f"=(({fct('sga_pay')}+{fct('sga_retire')}+{fct('sga_welfare')})/{ck}-{CM['severance']})/{loc(B['raw_lab'])}", P1, "판관비 급여, 퇴직급여, 복리후생비 (연결 주석 28)")
by("sg_dep", "감가상각비 중 판관비 비중", f"={fct('sga_dep')}/{ck}/{h('n_dep')}", P1, "연결 주석 28")
by("sg_oth", "수출제비용과 고정성 경비 중 판관비 비중", f"=({h('i_sga')}-{CM['severance']}-{h('n_amort')}-{fct('sga_dep')}/{ck}-({fct('sga_pay')}+{fct('sga_retire')}+{fct('sga_welfare')})/{ck}+{CM['severance']})/({loc(B['raw_ex'])}+{loc(B['raw_fix'])})", P1, "판관비 합계에서 역산")
for k, lab, a_, b_, why in (("dso", "매출채권 회전일", "receivables", "revenue", "매출 기준"), ("dio", "재고자산 회전일", "inventory", "cogs", "매출원가 기준"), ("dpo", "매입채무 회전일", "payables", "cogs", "매출원가 기준")):
    d25 = f"{h('revenue','G')}" if b_ == "revenue" else f"({h('revenue','G')}-{h('gross_profit','G')})"
    by(k + "25", lab + ", 2025년 말", f"={h('b_' + a_, 'D')}/{d25}*365", N1, why)
    by(k + "26", lab + ", 3Q26 (최근 12개월)", f"={h('b_' + a_, 'C')}/{h('i_' + b_, 'I')}*365", N1, why)
r += 1
head(BY, r, ["사후 검증: 2025년 1~9월 이익 재현", "값", "", "", "", "", "계산과 근거"])
r += 1
fr = f"({fxv('usd_9m25')}/{loc(B['fx9'])}-1)"
s0 = r
put(BY, f"B{r}", "고정환율 매출, 열전지 제외")
put(BY, f"C{r}", "=" + "+".join(f"D{GB[g]}/(1+G{GB[g]}*{fr})" for g in ("bobbin", "high_temp", "wound", "service")) + f"+(D{de}-{fct('goods_sales_9m25')}/{ck})/(1+(E{GB['ampoule']}*G{GB['ampoule']}+E{GB['other']}*G{GB['other']})/(E{GB['ampoule']}+E{GB['other']})*{fr})", N1)
note(BY, f"H{r}", "2025년 1~9월 매출을 2026년 1~9월 환율로 환산")
r += 1
put(BY, f"B{r}", "2026년 물량 증가율")
put(BY, f"C{r}", f"=(E{GT}-E{GB['thermal']})/C{s0}-1", P1)
gq = f"C{r}"
r += 1
put(BY, f"B{r}", "모델 원가 구조로 계산한 영업이익")
put(BY, f"C{r}", f"={h('i_revenue','G')}-{loc(CB['mat'])}/(1+{gq})*(1+{CM['umat']}*{fr})-({loc(CB['var'])}+{loc(CB['ex'])})/(1+{gq})-{loc(CB['lab'])}/((1+{CM['wage']})*(1+{CM['labor_el']}*{gq}))-{loc(CB['fix'])}/((1+{CM['cpi']})*(1+{CM['fix_el']}*{gq}))-{fct('goods_sales_9m25')}/{ck}*{loc(B['gr'])}-{h('n_dep','E')}-{h('n_amort','E')}", N1, bold=True)
note(BY, f"H{r}", "2026년 원가 구조를 2025년 물량, 환율, 임금으로 되돌림")
B["back"] = f"Base_Year!$C${r}"
r += 1
put(BY, f"B{r}", "실제 영업이익")
put(BY, f"C{r}", f"={h('i_operating_income','G')}", N1)
r += 1
put(BY, f"B{r}", "오차", bold=True)
put(BY, f"C{r}", f"=C{r-2}/C{r-1}-1", P1, bold=True)
note(BY, f"H{r}", "원가 구조 가정이 추정에 쓰지 않은 기간의 이익을 얼마나 설명하는지 확인")
B["back_err"] = f"Base_Year!$C${r}"
BY.freeze_panes = "C5"
for k, f in dict(umat=f"={B['umat']}", dso=f"=AVERAGE({B['dso25']},{B['dso26']})", dio=f"=AVERAGE({B['dio25']},{B['dio26']})", dpo=f"=AVERAGE({B['dpo25']},{B['dpo26']})", maint=f"=Hist!$C${H['maint']}").items():
    put(AS, f"D{CALC[k]}", f, P2 if k == "maint" else P1 if k == "umat" else N1, fill=KEY if k in KEYS else None)

# ------------------------------------------------------------------ 케이스 정의
CASES = [("base", "기본", 1, {}), ("bear", "약세", 2, {}), ("bull", "강세", 3, {}), ("fx1240", "환율 1,240원", 1, dict(fx=1240)), ("fx1290", "환율 1,290원", 1, dict(fx=1290)), ("fx1390", "환율 1,390원", 1, dict(fx=1390)), ("fx1440", "환율 1,440원", 1, dict(fx=1440)),
         ("fx9m", "환율 2026년 1~9월 평균", 1, dict(fx="=" + B["fx9"])), ("g_dn", "기존 사업 성장률 2%p 하락", 1, dict(g=-.02)), ("g_up", "기존 사업 성장률 2%p 상승", 1, dict(g=.02)), ("m_dn", "기존 사업 이익률 2%p 하락", 1, dict(m=-.02)), ("m_up", "기존 사업 이익률 2%p 상승", 1, dict(m=.02)),
         ("nb0", "신사업 투자 후 매출 없음", 1, dict(nb=0)), ("nb3300", "신사업 2031E 매출 3,300억원 (회사 IR 목표)", 1, dict(nb=5)), ("noexp", "증설 미실행", 1, dict(ex=0)), ("um50", "재료비 달러 연동 50%", 1, dict(um=.5)), ("um90", "재료비 달러 연동 90%", 1, dict(um=.9)),
         ("dio", "재고 회전일 20일 증가", 1, dict(dio=20)), ("user", "사용자 지정", 1, {})]
CR = {k: 6 + i for i, (k, *_) in enumerate(CASES)}
head(CS, 5, ["케이스", "시나리오", "환율", "성장률 조정", "이익률 조정", "신사업 배율", "증설 (1/0)", "재료비 달러 연동", "재고일 조정", "주당 가치 (원)", "기본 대비", "기준주가 대비", "2027E 매출", "2027E 영업이익"])
for i, (k, lab, sc, kw) in enumerate(CASES):
    r = 6 + i
    put(CS, f"B{r}", lab, bold=i < 3)
    put(CS, f"C{r}", sc, "0", "input", align="center")
    fxd = f"=CHOOSE(C{r},Assumptions!$I${AY['fx']},Assumptions!$N${AY['fx']},Assumptions!$S${AY['fx']})"
    put(CS, f"D{r}", kw.get("fx", fxd), N0, "input" if isinstance(kw.get("fx"), int) else None)
    put(CS, f"E{r}", kw.get("g", 0), P1, "input")
    put(CS, f"F{r}", kw.get("m", 0), P1, "input")
    put(CS, f"G{r}", kw.get("nb", 1), '0.0', "input")
    put(CS, f"H{r}", kw.get("ex", 1), "0", "input", align="center")
    put(CS, f"I{r}", kw.get("um", "=" + CM["umat"]), P1, "input" if "um" in kw else None)
    put(CS, f"J{r}", kw.get("dio", 0), N0, "input")
note(CS, "B4", "시나리오 1 기본, 2 약세, 3 강세. 성장률 조정은 신사업을 뺀 모든 제품에 적용")
CS.freeze_panes = "C6"

# ------------------------------------------------------------------ 케이스 블록 틀
NC, W0, WB = len(CASES), 8, 9
LAB = ["1~9월 2026A", "4Q26E", "2026E", "2027E", "2028E", "2029E", "2030E", "2031E"]
SPEC = {}


def layout(ws, specs, first=6):
    """행 목록을 배치한다. specs: (key, label, unit, note) 또는 문자열(소제목)."""
    rows, r = {}, first
    for s in specs:
        if isinstance(s, str):
            section(ws, r, s)
        elif s is not None:
            rows[s[0]] = r
            put(ws, f"B{r}", s[1], bold=len(s) > 4)
            put(ws, f"C{r}", s[2], align="center", size=9)
            put(ws, f"D{r}", s[3], size=9)
        r += 1
    SPEC[ws.title] = rows
    head(ws, 5, ["항목", "단위", "계산과 근거", "2024A", "2025A"], fills=[HEAD, HEAD, HEAD, ACT, ACT])
    ws.freeze_panes = "H6"
    for b, (k, lab, *_) in enumerate(CASES):
        s = W0 + b * WB
        c = ws.cell(4, s, f"=Cases!$B${CR[k]}")
        c.font = Font(name=FN, size=11, bold=True, color=NAVY)
        head(ws, 5, LAB, start=s, fills=[ACT, EST, EST] + [EST] * 5)
        for j in range(WB):
            cd = ws.column_dimensions[L(s + j)]
            cd.width = 10.5 if j < 8 else 2
            if b >= 3:
                cd.outlineLevel, cd.hidden = 1, True
    ws.sheet_format.outlineLevelCol = 1


def fill(ws, key, fn, fmt, cols=range(8), bold=False):
    """fn(b, j) → 수식. b: 블록 번호, j: 0=1~9월, 1=4Q26, 2=2026, 3~7=2027~2031."""
    r = SPEC[ws.title][key]
    for b in range(NC):
        for j in cols:
            f = fn(b, j)
            if f is not None:
                put(ws, f"{L(W0 + b * WB + j)}{r}", f, fmt, bold=bold, left=j == 1)


def X(sheet_, key, b, j, here=None, abs_=False):
    ref = f"{L(W0 + b * WB + j)}{SPEC[sheet_][key]}"
    if abs_:
        ref = f"${L(W0 + b * WB + j)}${SPEC[sheet_][key]}"
    return ref if here == sheet_ else f"{sheet_}!{ref}"


AYX = lambda k, b, j: f"INDEX(Assumptions!$I${AY[k]}:$W${AY[k]},({X('Revenue','sc',b,0,abs_=True)}-1)*5+{j-2})"
GK = list(GR)
glab = lambda g: GR[g][0]

layout(RV, ["케이스 조건", ("sc", "시나리오", "", "Cases 시트에서 연결"), ("p_fx", "환율 (2027년 이후)", "원", "Cases"), ("p_g", "성장률 조정", "%p", "Cases"), ("p_m", "이익률 조정", "%p", "Cases"), ("p_nb", "신사업 배율", "배", "Cases"), ("p_ex", "증설 실행 여부", "", "Cases"), ("p_um", "재료비 달러 연동", "%", "Cases"), ("p_dio", "재고 회전일 조정", "일", "Cases"),
            None, "환율", ("usd", "원달러 평균", "원", "1~9월 실적, 4Q26은 12월 21일까지 평균 (M3, M4)"), ("cad", "원캐나다달러 평균", "원", "2027년 이후 미국달러와 같은 비율로 변동"),
            None, "성장률 (고정환율, 전년 대비)"] + [("g_" + g, glab(g), "%", "4Q26은 전년 동기 대비" if g == "bobbin" else "") for g in GK] + [("g_inn", "Innova (캐나다달러)", "%", "4Q26은 1~9월 분기 평균 대비")]
       + [None, "고정환율 매출 (2026년 1~9월 평균 환율)"] + [("v_" + g, glab(g), "억원", "") for g in GK] + [("v_x", "열전지 제외 합계 (물량 지수)", "억원", "비용 추정의 물량 기준"), ("v_t", "합계", "억원", "")]
       + [None, "원화 매출"] + [("r_" + g, glab(g), "억원", "고정환율 매출 × (1 + 달러 비중 × 환율 변화율)" if g == "bobbin" else "") for g in GK]
       + [("innc", "Innova 매출 (백만 캐나다달러)", "", "기능통화 기준 성장"), ("inn", "Innova 매출 (원화 환산)", "억원", "캐나다달러 매출 × 평균환율"), ("elim", "연결 제거", "억원", "Innova 매출 대비 일정 비율"), ("nb", "신사업 (드론용 전지, 커패시터)", "억원", "시나리오별 가정 × 배율"), ("rev", "매출 합계", "억원", "", 1), ("yoy", "증가율", "%", ""), ("ccy", "환율 효과를 뺀 증가율 (신사업 포함)", "%", "전년 환율을 유지한 경우")])
PCOL = dict(sc="C", p_fx="D", p_g="E", p_m="F", p_nb="G", p_ex="H", p_um="I", p_dio="J")
for k, c in PCOL.items():
    fill(RV, k, lambda b, j, c=c: f"=Cases!${c}${6 + b}", dict(p_fx=N0, p_g=P1, p_m=P1, p_nb="0.0", p_um=P1, p_dio=N0).get(k, "0"), [0])
fill(RV, "usd", lambda b, j: "=" + (B["fx9"] if j == 0 else fxv("usd_4q26") if j == 1 else f"({X('Revenue','usd',b,0,'Revenue')}*3+{X('Revenue','usd',b,1,'Revenue')})/4" if j == 2 else X("Revenue", "p_fx", b, 0, "Revenue", True)), N1)
fill(RV, "cad", lambda b, j: "=" + (B["cad9"] if j == 0 else fxv("cad_4q26") if j == 1 else f"({X('Revenue','cad',b,0,'Revenue')}*3+{X('Revenue','cad',b,1,'Revenue')})/4" if j == 2 else f"{X('Revenue','usd',b,j,'Revenue')}*{B['cad_x']}"), N1)
R_ = lambda k, b, j: X("Revenue", k, b, j, "Revenue")
for g in GK:
    u = f"Base_Year!$G${GB[g]}"
    fill(RV, "g_" + g, lambda b, j, g=g: f"={CM['q4_' + g]}" if j == 1 else f"={AYX('g_' + g, b, j)}+{X('Revenue','p_g',b,0,'Revenue',True)}" if j > 2 else None, P1)
    fill(RV, "v_" + g, lambda b, j, g=g, u=u: f"=Base_Year!$E${GB[g]}" if j == 0 else f"=Base_Year!$F${GB[g]}*(1+{u}*({B['fx9']}/{fxv('usd_4q25')}-1))*(1+{R_('g_' + g, b, 1)})" if j == 1 else f"={R_('v_' + g, b, 0)}+{R_('v_' + g, b, 1)}" if j == 2 else f"={R_('v_' + g, b, j-1)}*(1+{R_('g_' + g, b, j)})", N1)
    fill(RV, "r_" + g, lambda b, j, g=g, u=u: f"={R_('r_' + g, b, 0)}+{R_('r_' + g, b, 1)}" if j == 2 else f"={R_('v_' + g, b, j)}*(1+{u}*({R_('usd', b, j)}/{B['fx9']}-1))", N1)
    for c, yr in (("E", "fy2024"), ("F", "fy2025")):
        put(RV, f"{c}{SPEC['Revenue']['r_' + g]}", "=" + sm(GR[g][1], yr), N1)
rng = lambda p, b, j: "+".join(R_(p + g, b, j) for g in GK if g != "thermal")
fill(RV, "g_inn", lambda b, j: f"={CM['q4_innova']}" if j == 1 else f"={AYX('g_innova', b, j)}+{X('Revenue','p_g',b,0,'Revenue',True)}" if j > 2 else None, P1)
fill(RV, "v_x", lambda b, j: "=" + rng("v_", b, j), N1)
fill(RV, "v_t", lambda b, j: f"={R_('v_x', b, j)}+{R_('v_thermal', b, j)}", N1)
fill(RV, "innc", lambda b, j: f"={B['inn9c']}" if j == 0 else f"={R_('innc', b, 0)}/3*(1+{R_('g_inn', b, 1)})" if j == 1 else f"={R_('innc', b, 0)}+{R_('innc', b, 1)}" if j == 2 else f"={R_('innc', b, j-1)}*(1+{R_('g_inn', b, j)})", N1)
fill(RV, "inn", lambda b, j: f"={B['inn9']}" if j == 0 else f"={R_('inn', b, 0)}+{R_('inn', b, 1)}" if j == 2 else f"={R_('innc', b, j)}*{R_('cad', b, j)}/100", N1)
fill(RV, "elim", lambda b, j: f"={R_('inn', b, j)}*{B['elim']}", N1)
fill(RV, "nb", lambda b, j: f"={AYX('new_rev', b, j)}*{X('Revenue','p_nb',b,0,'Revenue',True)}*{X('Revenue','p_ex',b,0,'Revenue',True)}" if j > 2 else 0, N1)
fill(RV, "rev", lambda b, j: f"=SUM({R_('r_' + GK[0], b, j)}:{R_('r_' + GK[-1], b, j)})+{R_('inn', b, j)}+{R_('elim', b, j)}+{R_('nb', b, j)}", N0, bold=True)
fill(RV, "yoy", lambda b, j: f"={R_('rev', b, 2)}/{h('revenue','G')}-1" if j == 2 else f"={R_('rev', b, j)}/{R_('rev', b, j-1)}-1" if j > 2 else f"={R_('rev', b, 0)}/{h('i_revenue','G')}-1" if j == 0 else f"={R_('rev', b, 1)}/({h('revenue','G')}-{h('i_revenue','G')})-1", P1)
# 전년 환율로 다시 계산한 매출 대비 증가율
fill(RV, "ccy", lambda b, j: "=(" + "+".join(f"{R_('v_' + g, b, j)}*(1+Base_Year!$G${GB[g]}*({R_('usd', b, j-1)}/{B['fx9']}-1))" for g in GK) + f"+{R_('innc', b, j)}*{R_('cad', b, j-1)}/100*(1+{B['elim']})+{R_('nb', b, j)})/{R_('rev', b, j-1)}-1" if j > 2 else None, P1)
for c, yr, hc in (("E", "fy2024", "F"), ("F", "fy2025", "G")):
    put(RV, f"{c}{SPEC['Revenue']['rev']}", f"=Hist!${hc}${H['revenue']}", N0, bold=True)
    put(RV, f"{c}{SPEC['Revenue']['yoy']}", f"=Hist!${hc}${H['revenue']}/Hist!${chr(ord(hc)-1)}${H['revenue']}-1", P1)
    s = "+".join(f"{c}{SPEC['Revenue']['r_' + g]}" for g in GK)
    put(RV, f"{c}{SPEC['Revenue']['elim']}", f"={c}{SPEC['Revenue']['rev']}-({s})", N1)
note(RV, f"D{SPEC['Revenue']['elim']}", "2024~2025년은 해외법인 순기여액 (매출 합계 - 별도 매출)")

layout(CO, ["물량과 환율", ("q", "물량 증가율 (열전지 제외, 고정환율)", "%", "Revenue의 물량 지수. 4Q26은 1~9월 분기 평균 대비"), ("fxc", "원가 적용 환율", "원", "재고 회전을 감안해 한 분기 늦게 반영"),
            None, "기존 사업 비용 (Innova와 신사업 제외)", ("mat", "재료비", "억원", "물량 × (1 + 달러 연동 비율 × 환율 변화율)"), ("thc", "열전지 매입원가", "억원", "열전지 매출 × 상품 원가율 87%"), ("lab", "인건비", "억원", "임금 상승률, 인원은 물량의 0.4배 증가. 4Q26은 계절 인건비 포함"),
            ("var", "외주비와 전력비", "억원", "물량 비례"), ("ex", "수출제비용", "억원", "원화 매출 비례"), ("fix", "고정성 경비", "억원", "물가 2%, 물량의 절반 연동"), ("sev", "일회성 퇴직금", "억원", "2Q26"),
            None, "상각 전 이익", ("arev", "기존 사업 매출", "억원", "제품 매출 합계 + 연결 제거"), ("adj", "이익률 조정", "%p", "시나리오 조정 + 케이스 조정"), ("ae", "기존 사업", "억원", ""), ("aem", "기존 사업 이익률 (상각 전)", "%", ""), ("ie", "Innova", "억원", "매출 × 상각 전 이익률"), ("ne", "신사업", "억원", "매출 × 이익률 + 초기 가동비용"), ("ebitda", "EBITDA", "억원", "", 1), ("em", "EBITDA 이익률", "%", ""),
            None, "영업이익", ("dep", "감가상각비", "억원", "CAPEX_DA 시트"), ("ppa", "인수 무형자산 상각비", "억원", "CAPEX_DA 시트. 2030년 9월 종료"), ("oam", "그 밖의 무형자산상각비", "억원", ""), ("ebit", "영업이익", "억원", "", 1), ("opm", "영업이익률", "%", ""),
            None, "손익계산서 형식", ("rev", "매출", "억원", ""), ("cogs", "매출원가", "억원", "매출 - 영업이익 - 판관비"), ("sga", "판매비와관리비", "억원", "인건비, 경비, 상각비를 공시 비중으로 배분"), ("cr", "매출원가율", "%", ""), ("sr", "판관비율", "%", ""),
            ("fi", "금융수익", "억원", "기초 순금융자산 × 3.0%. 2026년은 1~9월 실제 영업외손익 포함"), ("pt", "세전이익", "억원", ""), ("tx", "법인세", "억원", ""), ("ni", "순이익", "억원", "", 1), ("eps", "EPS", "원", "추정은 현재 유통주식 수, 실적은 공시 가중평균 기준"), ("roe", "ROE", "%", "기초와 기말 자본 평균"), ("eq", "자본총계", "억원", "전기 자본 + 순이익 - 배당"), ("dps", "주당 배당금", "원", "순이익 25%. 다음 해 4월 지급")])
C_ = lambda k, b, j: X("Costs", k, b, j, "Costs")
REV = lambda k, b, j: X("Revenue", k, b, j)
F1 = [1] + list(range(3, 8))
fill(CO, "q", lambda b, j: f"={REV('v_x', b, 1)}/({REV('v_x', b, 0)}/3)-1" if j == 1 else f"={REV('v_x', b, j)}/{REV('v_x', b, j-1)}-1" if j > 2 else None, P1)
fill(CO, "fxc", lambda b, j: f"={REV('usd', b, 0)}" if j == 0 else f"={fxv('usd_3q26')}*{CM['fx_lag']}+{REV('usd', b, 1)}*(1-{CM['fx_lag']})" if j == 1 else None if j == 2 else f"={REV('usd', b, 1 if j == 3 else j-1)}*{CM['fx_lag']}/4+{REV('usd', b, j)}*(1-{CM['fx_lag']}/4)", N1)
SUMQ = lambda k: (lambda b, j: f"={C_(k, b, 0)}+{C_(k, b, 1)}")


def cost(k, f, fmt=N1, bold=False):
    fill(CO, k, lambda b, j: SUMQ(k)(b, j) if j == 2 else f(b, j), fmt, bold=bold)


cost("mat", lambda b, j: f"={CB['mat']}*{REV('v_x', b, j)}/{REV('v_x', b, 0)}*(1+{X('Revenue','p_um',b,0,abs_=True)}*({C_('fxc', b, j)}/{B['fx9']}-1))")
cost("thc", lambda b, j: f"={REV('r_thermal', b, j)}*{B['gr']}")
cost("lab", lambda b, j: f"={CB['lab']}" if j == 0 else f"={C_('lab', b, 0)}/3+{CM['season_labor']}" if j == 1 else f"={C_('lab', b, j-1)}*(1+{CM['wage']})*(1+{CM['labor_el']}*{C_('q', b, j)})")
cost("var", lambda b, j: f"={CB['var']}*{REV('v_x', b, j)}/{REV('v_x', b, 0)}")
cost("ex", lambda b, j: f"={CB['ex']}*({'+'.join(REV('r_' + g, b, j) for g in GK if g != 'thermal')})/{REV('v_x', b, 0)}")
cost("fix", lambda b, j: f"={CB['fix']}" if j == 0 else f"={C_('fix', b, 0)}/3" if j == 1 else f"={C_('fix', b, j-1)}*(1+{CM['cpi']})*(1+{CM['fix_el']}*{C_('q', b, j)})")
fill(CO, "sev", lambda b, j: f"={CM['severance']}" if j in (0, 2) else 0, N1)
fill(CO, "arev", lambda b, j: f"={REV('rev', b, j)}-{REV('inn', b, j)}-{REV('nb', b, j)}", N1)
fill(CO, "adj", lambda b, j: f"={AYX('m_drift', b, j)}+{X('Revenue','p_m',b,0,abs_=True)}" if j > 2 else 0, P1)
cost("ae", lambda b, j: f"={C_('arev', b, j)}*(1+{C_('adj', b, j)})-SUM({C_('mat', b, j)}:{C_('sev', b, j)})", N1)
fill(CO, "aem", lambda b, j: f"={C_('ae', b, j)}/{C_('arev', b, j)}", P1)
cost("ie", lambda b, j: f"={REV('inn', b, j)}*" + (B["m_inn9"] if j == 0 else AYX("m_innova", b, max(j, 3))))
fill(CO, "ne", lambda b, j: f"={REV('nb', b, j)}*{AYX('new_margin', b, j)}+{AYX('new_start', b, j)}*{X('Revenue','p_ex',b,0,abs_=True)}" if j > 2 else 0, N1)
fill(CO, "ebitda", lambda b, j: f"={C_('ae', b, j)}+{C_('ie', b, j)}+{C_('ne', b, j)}", N0, bold=True)
fill(CO, "em", lambda b, j: f"={C_('ebitda', b, j)}/{C_('rev', b, j)}", P1)

layout(CX, ["유지보수 CAPEX", ("mr", "유지보수 CAPEX / 매출", "%", "2021~2025년 평균 (신사업 매출 제외)"), ("maint", "유지보수 CAPEX", "억원", "1~9월은 유형자산 취득액 전체"), ("rou", "리스 갱신 (사용권자산)", "억원", "사용권자산 상각비와 같은 금액"), ("icap", "무형자산 취득", "억원", "그 밖의 무형자산상각비와 같은 금액"),
            None, "증설 CAPEX (회사 계획 1,220억원)", ("exp", "증설 CAPEX", "억원", "4Q26부터 2031년까지 잔여 계획 전액"), ("cum", "누적 집행 (기집행 포함)", "억원", "계획 총액과 대사"), ("tot", "CAPEX 합계", "억원", "", 1),
            None, "기존 자산 감가상각비 (분류별 잔액 소진)"] + [("d_" + rec.key, rec.item, "억원", f"내용연수 {int(rec.life)}년, 9월 말 잔액까지만 상각") for rec in D["ppe"].itertuples(index=False) if rec.key not in ("land", "rou", "cip")]
       + [("dx", "기존 자산 소계", "억원", ""), None, "신규 자산 감가상각비", ("dm", "유지보수 자산", "억원", "내용연수 8년. 9월 말 건설중인자산 50억원 포함"), ("de", "증설 자산", "억원", "내용연수 10년"), ("drou", "사용권자산", "억원", ""), ("dep", "감가상각비 합계", "억원", "", 1), ("ppa", "인수 무형자산 상각비", "억원", "9월 말 잔액을 48개월로 정액 상각"), ("oam", "그 밖의 무형자산상각비", "억원", ""), ("da", "상각비 합계", "억원", "", 1),
          None, "유형자산과 투하자본", ("ppe", "유형자산 순액 (기말)", "억원", "전기 + CAPEX - 감가상각비"), ("ic", "투하자본", "억원", "유형자산 + 순운전자본 + 영업권과 무형자산"), ("roic", "ROIC (세후 영업이익 / 평균 투하자본)", "%", "영구구간 투자수익률 20%와 비교")])
K_ = lambda k, b, j: X("CAPEX_DA", k, b, j, "CAPEX_DA")
pp = lambda k, c: raw("ppe", k, c, "cheon")


def capx(k, f, fmt=N1, bold=False):
    fill(CX, k, lambda b, j: f"={K_(k, b, 0)}+{K_(k, b, 1)}" if j == 2 else f(b, j), fmt, bold=bold)


rouA = f"-{raw('ppe','rou','depreciation')}/{ck}/0.75"
fill(CX, "mr", lambda b, j: f"={CM['maint']}" if j in F1 else None, P2)
capx("maint", lambda b, j: f"={h('i_capex')}" if j == 0 else f"={K_('mr', b, j)}*({REV('rev', b, j)}-{REV('nb', b, j)})")
capx("rou", lambda b, j: f"=-{pp('rou','depreciation')}" if j == 0 else f"={rouA}" + ("/4" if j == 1 else ""))
capx("icap", lambda b, j: f"={B['oth_am9']}" if j == 0 else f"={B['oth_am9']}/3" if j == 1 else f"={B['oth_am9']}/0.75")
capx("exp", lambda b, j: f"={CM['exp_done']}" if j == 0 else f"={CM['exp_4q26']}*{X('Revenue','p_ex',b,0,abs_=True)}" if j == 1 else f"={AYX('exp_capex', b, j)}*{X('Revenue','p_ex',b,0,abs_=True)}")
fill(CX, "cum", lambda b, j: f"={K_('exp', b, 0)}" if j == 0 else f"={K_('cum', b, 0)}+{K_('exp', b, 1)}" if j in (1, 2) else f"={K_('cum', b, j-1)}+{K_('exp', b, j)}", N0)
capx("tot", lambda b, j: f"={K_('maint', b, j)}+{K_('rou', b, j)}+{K_('icap', b, j)}+{K_('exp', b, j)}", N0, True)
DK = [rec.key for rec in D["ppe"].itertuples(index=False) if rec.key not in ("land", "rou", "cip")]
for k in DK:
    an_ = f"-{raw('ppe', k, 'depreciation')}/{ck}"
    capx("d_" + k, lambda b, j, k=k, an_=an_: f"={an_}" if j == 0 else f"=MIN({an_}/3,{pp(k,'close')})" if j == 1 else f"=MAX(0,MIN({an_}/0.75,{pp(k,'close')}-{K_('d_' + k, b, 1)}" + (f"-SUM({K_('d_' + k, b, 3)}:{K_('d_' + k, b, j-1)})" if j > 3 else "") + "))")
capx("dx", lambda b, j: f"=SUM({K_('d_' + DK[0], b, j)}:{K_('d_' + DK[-1], b, j)})")
prior = lambda k, b, j: f"{K_(k, b, 1)}" + (f"+SUM({K_(k, b, 3)}:{K_(k, b, j-1)})" if j > 3 else "")
capx("dm", lambda b, j: 0 if j == 0 else f"=({pp('cip','close')}+{K_('maint', b, 1)}/2)/{CM['life_m']}/4" if j == 1 else f"=({pp('cip','close')}+{prior('maint', b, j)}+{K_('maint', b, j)}/2)/{CM['life_m']}")
capx("de", lambda b, j: 0 if j == 0 else f"={K_('exp', b, 1)}/2/{CM['life_e']}/4" if j == 1 else f"=({prior('exp', b, j)}+{K_('exp', b, j)}/2)/{CM['life_e']}")
capx("drou", lambda b, j: f"={K_('rou', b, j)}")
capx("dep", lambda b, j: f"={K_('dx', b, j)}+{K_('dm', b, j)}+{K_('de', b, j)}+{K_('drou', b, j)}", N0, True)
capx("ppa", lambda b, j: f"={B['ppa9']}" if j == 0 else f"={B['ppa_left']}*" + {1: "3/48", 7: "0", 6: "9/48"}.get(j, "12/48"))
capx("oam", lambda b, j: f"={K_('icap', b, j)}")
capx("da", lambda b, j: f"={K_('dep', b, j)}+{K_('ppa', b, j)}+{K_('oam', b, j)}", N0, True)
ppe_c = "SUM(" + RAWREF[("ppe", "land", "close")] + ":" + RAWREF[("ppe", "cip", "close")].replace("Raw_Data!", "") + ")/" + ck
fill(CX, "ppe", lambda b, j: f"={ppe_c}" if j == 0 else f"={K_('ppe', b, 0)}+{K_('maint', b, 1)}+{K_('rou', b, 1)}+{K_('exp', b, 1)}-{K_('dep', b, 1)}" if j in (1, 2) else f"={K_('ppe', b, j-1)}+{K_('maint', b, j)}+{K_('rou', b, j)}+{K_('exp', b, j)}-{K_('dep', b, j)}", N0)
C2 = [0, 1] + list(range(3, 8))
fill(CO, "dep", lambda b, j: f"={X('CAPEX_DA','dep',b,j)}", N1)
fill(CO, "ppa", lambda b, j: f"={X('CAPEX_DA','ppa',b,j)}", N1)
fill(CO, "oam", lambda b, j: f"={X('CAPEX_DA','oam',b,j)}", N1)
fill(CO, "ebit", lambda b, j: f"={C_('ebitda', b, j)}-{C_('dep', b, j)}-{C_('ppa', b, j)}-{C_('oam', b, j)}", N0, bold=True)
fill(CO, "opm", lambda b, j: f"={C_('ebit', b, j)}/{C_('rev', b, j)}", P1)
fill(CO, "rev", lambda b, j: f"={REV('rev', b, j)}", N0)
fill(CO, "cogs", lambda b, j: f"={C_('rev', b, j)}-{C_('ebit', b, j)}-{C_('sga', b, j)}", N0)
icost = lambda b, j: f"({REV('inn', b, j)}-{C_('ie', b, j)})/{B['pool']}"
cost("sga", lambda b, j: f"={B['sg_lab']}*({C_('lab', b, j)}+{icost(b, j)}*{B['raw_lab']})+{B['sg_oth']}*({C_('ex', b, j)}+{C_('fix', b, j)}+{icost(b, j)}*({B['raw_ex']}+{B['raw_fix']}))+{B['sg_dep']}*{C_('dep', b, j)}+{C_('ppa', b, j)}+{C_('oam', b, j)}+{C_('sev', b, j)}", N0)
fill(CO, "cr", lambda b, j: f"={C_('cogs', b, j)}/{C_('rev', b, j)}", P1)
fill(CO, "sr", lambda b, j: f"={C_('sga', b, j)}/{C_('rev', b, j)}", P1)
SHO = "(" + RAWREF[("balance_3q26", "shares_issued", "sep_2026")] + "-" + RAWREF[("balance_3q26", "treasury", "sep_2026")] + ")"

layout(NW, ["회전일", ("dso", "매출채권 회전일", "일", "2025년 말과 3Q26 평균"), ("dio", "재고자산 회전일", "일", "2025년 말과 3Q26 평균 + 케이스 조정"), ("dadv", "선급금 회전일", "일", "연말 정산을 감안해 5일"), ("dpo", "매입채무 회전일", "일", "2025년 말과 3Q26 평균"),
            None, "기말 잔액", ("ar", "매출채권 및 기타채권", "억원", "매출 × 회전일 / 365"), ("inv", "재고자산", "억원", "매출원가 × 회전일 / 365"), ("adv", "선급금", "억원", "매출원가 × 회전일 / 365"), ("ap", "매입채무 및 기타채무", "억원", "매출원가 × 회전일 / 365"), ("nwc", "순운전자본", "억원", "", 1), ("rt", "순운전자본 / 매출", "%", ""), None, ("dn", "순운전자본 증가", "억원", "4Q26은 9월 말 대비, 이후 전년 말 대비", 1)])
W_ = lambda k, b, j: X("NWC", k, b, j, "NWC")
FY = list(range(2, 8))
for k, f in (("dso", lambda b, j: f"={CM['dso']}"), ("dio", lambda b, j: f"={CM['dio']}+{X('Revenue','p_dio',b,0,abs_=True)}"), ("dadv", lambda b, j: f"={CM['dadv']}"), ("dpo", lambda b, j: f"={CM['dpo']}")):
    fill(NW, k, f, N1, FY)
for k, hk, dk, base_ in (("ar", "receivables", "dso", "rev"), ("inv", "inventory", "dio", "cogs"), ("adv", "advances", "dadv", "cogs"), ("ap", "payables", "dpo", "cogs")):
    fill(NW, k, lambda b, j, hk=hk, dk=dk, base_=base_, k=k: f"={h('b_' + hk, 'C')}" if j == 0 else f"={W_(k, b, 2)}" if j == 1 else f"={X('Costs', base_, b, j)}*{W_(dk, b, j)}/365", N0)
    put(NW, f"F{SPEC['NWC'][k]}", f"={h('b_' + hk, 'D')}", N0)
fill(NW, "nwc", lambda b, j: f"={W_('ar', b, j)}+{W_('inv', b, j)}+{W_('adv', b, j)}-{W_('ap', b, j)}", N0, bold=True)
s = SPEC["NWC"]
put(NW, f"F{s['nwc']}", f"=F{s['ar']}+F{s['inv']}+F{s['adv']}-F{s['ap']}", N0, bold=True)
put(NW, f"F{s['rt']}", f"=F{s['nwc']}/{h('revenue','G')}", P1)
fill(NW, "rt", lambda b, j: f"={W_('nwc', b, j)}/{X('Costs', 'rev', b, j)}", P1, FY)
fill(NW, "dn", lambda b, j: f"={W_('nwc', b, 1)}-{W_('nwc', b, 0)}" if j == 1 else f"={W_('nwc', b, j)}-{W_('nwc', b, j-1)}" if j > 2 else None, N0, bold=True)
fill(CX, "ic", lambda b, j: f"={K_('ppe', b, j)}+{X('NWC','nwc',b,j)}+" + (f"{raw('balance_3q26','total_assets','sep_2026')}*0+{fct('goodwill_close','cheon')}+{B['ppa_left']}" if j == 0 else f"{fct('goodwill_close','cheon')}+{B['ppa_left']}-{K_('ppa', b, 1)}" + (f"-SUM({K_('ppa', b, 3)}:{K_('ppa', b, j)})" if j > 2 else "")), N0)
fill(CX, "roic", lambda b, j: f"={X('Costs','ebit',b,j)}*(1-{CM['tax']})/AVERAGE({K_('ic', b, j-1)},{K_('ic', b, j)})" if j > 2 else None, P1)

# ------------------------------------------------------------------ WACC
head(WA, 4, ["적용 할인율", "값", "", "", "", "", "", "근거"])
WR = {}
for i, (k, lab, f, fm, why) in enumerate((("rf", "무위험수익률", f"={CM['rf']}", P2, A["common"]["rf"]["why"]), ("braw", "관측 베타 (5년)", f"={CM['beta_raw']}", N2, "S3"), ("badj", "조정 베타", "=C6*2/3+1/3", '0.000', "관측값 2/3, 시장 평균 1/3 가중. 관측 베타가 낮아 보수적으로 조정"),
                                          ("mrp", "시장위험프리미엄", f"={CM['mrp']}", P2, A["common"]["mrp"]["why"]), ("ke", "자기자본비용", "=C5+C7*C8", '0.0000%', "반올림하지 않은 값을 사용"), ("kd", "세후 타인자본비용", f"={CM['kd']}*(1-{CM['tax']})", P2, "차입금이 없어 가중치 0%"), ("wd", "목표 부채비중", f"={CM['debt_w']}", P1, A["common"]["debt_w"]["why"]), ("wacc", "WACC", "=C9*(1-C11)+C10*C11", '0.0000%', "DCF에 연결")), 5):
    put(WA, f"B{i}", lab, bold=k == "wacc")
    put(WA, f"C{i}", f, fm, bold=k == "wacc")
    put(WA, f"I{i}", why, size=9, wrap=True)
    WR[k] = i
WACC = f"WACC!$C${WR['wacc']}"
section(WA, 14, "비교기업 베타와 자본구조")
head(WA, 15, ["기업", "관측 베타", "부채 / 자본 (장부)", "부채 / 시가총액", "세율", "무차입 베타", "", "비고"])
pk = list(D["peers"].ticker)
for i, t in enumerate(pk, 16):
    pr = lambda c, t=t: raw("peers", t, c)
    put(WA, f"B{i}", "=" + pr("company"))
    put(WA, f"C{i}", "=" + pr("beta"), N2)
    put(WA, f"D{i}", "=" + pr("de"), N2)
    put(WA, f"E{i}", f"=({pr('ev')}-{pr('market_cap')})/{pr('market_cap')}", N2)
    put(WA, f"F{i}", "=" + pr("tax"), P1)
    put(WA, f"G{i}", f"=C{i}/(1+(1-F{i})*MAX(E{i},0))", N2)
note(WA, "I16", "시장가치 기준 순부채를 사용해 무차입 베타 계산")
note(WA, "I17", "EVE Energy는 전기차용이 주력, Maxell은 겹치는 사업이 매출의 일부")
put(WA, "B20", "평균", bold=True)
for c, fm in (("C", N2), ("E", N2), ("G", N2)):
    put(WA, f"{c}20", f"=AVERAGE({c}16:{c}19)", fm, bold=True)
section(WA, 22, "대안 산정")
head(WA, 23, ["방법", "베타", "부채비중", "WACC", "주당 가치 (원)", "", "", "설명"])
alts = [("적용 (조정 베타, 무차입)", "=C7", "=C11", "=C12", "기본"), ("관측 베타 그대로", "=C6", "0", "=$C$5+C25*$C$8", "베타 0.60은 거래가 적은 기간을 포함해 과소 추정 가능성"),
        ("비교기업 무차입 베타 평균 (조정)", "=G20*2/3+1/3", "0", "=$C$5+C26*$C$8", "사업 구성이 다른 회사가 섞여 있어 참고용"),
        ("부채비중 10% 가정", "=C7*(1+(1-" + CM["tax"] + ")*D27/(1-D27))", "0.1", "=($C$5+C27*$C$8)*(1-D27)+$C$10*D27", "차입을 써도 베타가 올라 할인율 차이는 작음"), ("규모 프리미엄 1.4%p 가산", "=C7", "0", "=C12+0.014", "시가총액 1조원대 기업에 추가 위험을 반영하는 경우")]
for i, (lab, b_, d_, w_, why) in enumerate(alts, 24):
    put(WA, f"B{i}", lab)
    put(WA, f"C{i}", b_, N2)
    put(WA, f"D{i}", d_ if d_.startswith("=") else float(d_), P1, None if d_.startswith("=") else "input")
    put(WA, f"E{i}", w_, P2)
    put(WA, f"I{i}", why, size=9, wrap=True)

# ------------------------------------------------------------------ DCF
layout(DC, ["기준일", ("vd", "평가기준일", "", "주가 기준일과 같음"), ("bd", "재무정보 기준일", "", "최근 공시 재무상태표"), ("d1", "평가기준일까지 지난 일수", "일", "이 기간의 현금흐름은 순금융자산에 이월"), ("d2", "연말까지 남은 일수", "일", "이 기간의 현금흐름만 할인 대상"), ("sh", "4Q26 현금흐름 중 할인 대상 비율", "%", ""),
            None, "잉여현금흐름", ("ebit", "영업이익", "억원", "Costs"), ("tax", "세금", "억원", "영업이익 × 23%"), ("da", "상각비", "억원", "CAPEX_DA"), ("cx", "CAPEX", "억원", "CAPEX_DA"), ("dn", "순운전자본 증가", "억원", "NWC"), ("fcff", "잉여현금흐름 (FCFF)", "억원", "", 1),
            None, "할인 (기중 현금흐름)", ("cf", "할인 대상 현금흐름", "억원", "4Q26은 남은 일수 비율만 반영"), ("n", "할인기간", "년", "남은 기간의 중간, 이후 각 연도 중간"), ("df", "할인계수", "", "WACC 반올림 없음"), ("pv", "현재가치", "억원", ""),
            None, "영구가치", ("tn", "2032년 세후 영업이익", "억원", "2031년 × (1 + 영구성장률)"), ("rr", "재투자율", "%", "영구성장률 ÷ 신규투자 수익률"), ("tv", "2031년 말 이후 영구가치", "억원", "세후 영업이익 × (1 - 재투자율) ÷ (WACC - 성장률)"), ("ptv", "영구가치의 현재가치", "억원", "영구구간 현금흐름도 연중 발생하므로 2031년과 같은 할인계수"),
            None, "주주가치", ("spv", "추정기간 현재가치", "억원", ""), ("ev", "영업가치", "억원", "", 1), ("fin", "금융자산, 9월 말", "억원", "현금, 단기 및 장기 금융상품. 사용제한예금 1.6억원 제외"), ("roll", "평가기준일까지 현금흐름 이월", "억원", "4Q26 FCFF의 지난 일수 비율 + 세후 금융수익"), ("rev", "달러 금융자산 환율 변동", "억원", "2025년 말 달러 현금과 금융상품 4,821만 달러 × 9월 말 이후 환율 변화"), ("ls", "리스부채", "억원", "연결 재무상태표"), ("pn", "순확정급여부채 (세후)", "억원", "연결 재무상태표"), ("lt", "소송 우발부채 (세후)", "억원", "기본은 0. 민감도에 전액 표시"), ("oc", "영업 필요현금", "억원", "기본은 0. 민감도에 표시"), ("eq", "주주가치", "억원", "", 1), ("ns", "유통주식 수", "만주", "발행 45,139,477주 - 자기주식 191,318주. 희석증권 없음"), ("ps", "주당 가치", "원", "", 1), ("nf", "순금융자산", "억원", "금융자산 + 이월 + 환율 - 리스 - 퇴직급여"),
            None, "점검", ("tvs", "영구가치 비중", "%", "영업가치 대비"), ("tvm", "영구가치 / 2031E EBITDA", "배", ""), ("bal", "순금융자산 추이 (기말)", "억원", "배당 25% 반영")])
D_ = lambda k, b, j: X("DCF", k, b, j, "DCF")
one = lambda k, f, fm, bold=False: fill(DC, k, lambda b, j: f(b), fm, [0], bold)
one("vd", lambda b: f"={CM['val_date']}", DT)
one("bd", lambda b: f"={CM['bs_date']}", DT)
one("d1", lambda b: f"={D_('vd', b, 0)}-{D_('bd', b, 0)}", N0)
one("d2", lambda b: f"=DATE(YEAR({D_('vd', b, 0)}),12,31)-{D_('vd', b, 0)}", N0)
one("sh", lambda b: f"={D_('d2', b, 0)}/({D_('d1', b, 0)}+{D_('d2', b, 0)})", P1)
fill(DC, "ebit", lambda b, j: f"={X('Costs','ebit',b,j)}", N0, F1)
fill(DC, "tax", lambda b, j: f"=-{D_('ebit', b, j)}*{CM['tax']}", N0, F1)
fill(DC, "da", lambda b, j: f"={X('CAPEX_DA','da',b,j)}", N0, F1)
fill(DC, "cx", lambda b, j: f"=-{X('CAPEX_DA','tot',b,j)}", N0, F1)
fill(DC, "dn", lambda b, j: f"=-{X('NWC','dn',b,j)}", N0, F1)
fill(DC, "fcff", lambda b, j: f"=SUM({D_('ebit', b, j)}:{D_('dn', b, j)})", N0, F1, True)
fill(DC, "cf", lambda b, j: f"={D_('fcff', b, 1)}*{D_('sh', b, 0)}" if j == 1 else f"={D_('fcff', b, j)}", N1, F1)
fill(DC, "n", lambda b, j: f"={X('DCF','d2',b,0,'DCF',True)}/365" + ("/2" if j == 1 else f"+{j-3}+0.5"), '0.000', F1)
fill(DC, "df", lambda b, j: f"=1/(1+{WACC})^{D_('n', b, j)}", '0.0000', F1)
fill(DC, "pv", lambda b, j: f"={D_('cf', b, j)}*{D_('df', b, j)}", N1, F1)
one("tn", lambda b: f"={D_('ebit', b, 7)}*(1-{CM['tax']})*(1+{CM['tg']})", N0)
one("rr", lambda b: f"={CM['tg']}/{CM['ronic']}", P1)
one("tv", lambda b: f"={D_('tn', b, 0)}*(1-{D_('rr', b, 0)})/({WACC}-{CM['tg']})", N0)
one("ptv", lambda b: f"={D_('tv', b, 0)}*{D_('df', b, 7)}", N0)
one("spv", lambda b: f"={D_('pv', b, 1)}+SUM({D_('pv', b, 3)}:{D_('pv', b, 7)})", N0)
one("ev", lambda b: f"={D_('spv', b, 0)}+{D_('ptv', b, 0)}", N0, True)
one("fin", lambda b: f"={h('b_cash','C')}+{h('b_st_fin','C')}+{h('b_lt_fin','C')}-{fct('restricted')}", N0)
one("roll", lambda b: f"={D_('fcff', b, 1)}*(1-{D_('sh', b, 0)})+{D_('fin', b, 0)}*{CM['fin_yield']}*{D_('d1', b, 0)}/365*(1-{CM['tax']})", N0)
one("rev", lambda b: f"=({fct('usd_cash')}+{fct('usd_fin')})*({fxv('usd_spot')}-{fxv('usd_sep')})/{RAWREF[('unit','won','v')]}", N1)
one("ls", lambda b: f"=-({h('b_lease_st','C')}+{h('b_lease_lt','C')})", N1)
one("pn", lambda b: f"=-{h('b_pension','C')}*(1-{CM['tax']})", N1)
one("lt", lambda b: f"=-{raw('balance_3q26','itron_usd','sep_2026')}*{fxv('usd_spot')}/{RAWREF[('unit','won','v')]}*(1-{CM['tax']})*{CM['itron_p']}", N1)
one("oc", lambda b: f"=-{CM['opcash']}*{X('Revenue','rev',b,3)}", N1)
one("eq", lambda b: f"=SUM({D_('ev', b, 0)}:{D_('oc', b, 0)})", N0, True)
one("ns", lambda b: f"={SHO}/10000", '#,##0.0')
one("ps", lambda b: f"={D_('eq', b, 0)}*10000/{D_('ns', b, 0)}", N0, True)
one("nf", lambda b: f"=SUM({D_('fin', b, 0)}:{D_('pn', b, 0)})", N0)
one("tvs", lambda b: f"={D_('ptv', b, 0)}/{D_('ev', b, 0)}", P1)
one("tvm", lambda b: f"={D_('tv', b, 0)}/{X('Costs','ebitda',b,7)}", X1)
fi = lambda b, j: X("Costs", "fi", b, j)
fill(DC, "bal", lambda b, j: f"={D_('fin', b, 0)}" if j == 0 else f"={D_('bal', b, 0)}+{D_('fcff', b, 1)}+{fi(b, 1)}*(1-{CM['tax']})" if j in (1, 2) else f"={D_('bal', b, j-1)}+{D_('fcff', b, j)}+{fi(b, j)}*(1-{CM['tax']})-{CM['payout']}*{X('Costs','ni',b,j-1)}", N0)
# 순이익 (Costs)
fill(CO, "fi", lambda b, j: f"={h('i_nonop')}" if j == 0 else f"={X('DCF','bal',b,0)}*{CM['fin_yield']}/4" if j == 1 else f"={C_('fi', b, 0)}+{C_('fi', b, 1)}" if j == 2 else f"={X('DCF','bal',b,j-1)}*{CM['fin_yield']}", N1)
fill(CO, "pt", lambda b, j: f"={C_('ebit', b, j)}+{C_('fi', b, j)}", N0)
fill(CO, "tx", lambda b, j: f"={h('i_tax')}" if j == 0 else f"={C_('tx', b, 0)}+{C_('tx', b, 1)}" if j == 2 else f"={C_('pt', b, j)}*{CM['tax']}", N0)
fill(CO, "ni", lambda b, j: f"={C_('pt', b, j)}-{C_('tx', b, j)}", N0, bold=True)
fill(CO, "eps", lambda b, j: f"={C_('ni', b, 0)}*{RAWREF[('unit','won','v')]}/{fct('wavg_shares')}" if j == 0 else f"={C_('ni', b, j)}*{RAWREF[('unit','won','v')]}/{SHO}", N0)
fill(CO, "eq", lambda b, j: f"={h('b_equity','C')}" if j == 0 else f"={C_('eq', b, 0)}+{C_('ni', b, 1)}" if j in (1, 2) else f"={C_('eq', b, j-1)}+{C_('ni', b, j)}-{CM['payout']}*{C_('ni', b, j-1)}", N0)
fill(CO, "roe", lambda b, j: f"={C_('ni', b, 2)}/AVERAGE({h('b_equity','D')},{C_('eq', b, 2)})" if j == 2 else f"={C_('ni', b, j)}/AVERAGE({C_('eq', b, j-1)},{C_('eq', b, j)})" if j > 2 else None, P1)
fill(CO, "dps", lambda b, j: f"={C_('eps', b, j)}*{CM['payout']}" if j > 1 else None, N0)
s = SPEC["Costs"]
for c, hc in (("E", "F"), ("F", "G")):
    for k, f, fm in (("rev", f"=Hist!${hc}${H['revenue']}", N0), ("cogs", f"=Hist!${hc}${H['revenue']}-Hist!${hc}${H['gross_profit']}", N0), ("sga", f"=Hist!${hc}${H['gross_profit']}-Hist!${hc}${H['operating_income']}", N0), ("ebit", f"=Hist!${hc}${H['operating_income']}", N0), ("ni", f"=Hist!${hc}${H['net_income']}", N0),
                     ("ebitda", f"=Hist!${hc}${H['operating_income']}+Hist!${hc}${H['da']}", N0), ("eq", f"=Hist!${hc}${H['equity']}", N0)):
        put(CO, f"{c}{s[k]}", f, fm)
    for k, f in (("opm", "ebit"), ("cr", "cogs"), ("sr", "sga"), ("em", "ebitda")):
        put(CO, f"{c}{s[k]}", f"={c}{s[f]}/{c}{s['rev']}", P1)
    put(CO, f"{c}{s['eps']}", f"={c}{s['ni']}*{RAWREF[('unit','won','v')]}/{SHO}", N0)
    put(CO, f"{c}{s['roe']}", f"={c}{s['ni']}/AVERAGE(Hist!${chr(ord(hc)-1)}${H['equity']},Hist!${hc}${H['equity']})", P1)
    put(CX, f"{c}{SPEC['CAPEX_DA']['tot']}", f"=Hist!${hc}${H['capex']}", N0)
    put(CX, f"{c}{SPEC['CAPEX_DA']['da']}", f"=Hist!${hc}${H['da']}", N0)
note(CO, f"D{s['eps']}", "2024~2025년도 비교를 위해 현재 유통주식 수로 환산")

# ------------------------------------------------------------------ Cases 결과
PX = CM["price"]
for i, (k, *_r) in enumerate(CASES):
    r = 6 + i
    put(CS, f"K{r}", f"={X('DCF','ps',i,0)}", N0, bold=True)
    put(CS, f"L{r}", f"=K{r}-$K$6", N0)
    put(CS, f"M{r}", f"=K{r}/{PX}-1", P1)
    put(CS, f"N{r}", f"={X('Revenue','rev',i,3)}", N0)
    put(CS, f"O{r}", f"={X('Costs','ebit',i,3)}", N0)
r = 6 + NC + 1
section(CS, r, "WACC와 영구성장률에 따른 주당 가치 (원)")
r += 1
SENS = r
head(CS, r, ["WACC \\ 영구성장률"] + [""] * 5)
for j, dg in enumerate((-.01, -.005, 0, .005, .01)):
    put(CS, f"{L(3 + j)}{r}", f"={CM['tg']}+{dg}" if dg else f"={CM['tg']}", P1, bold=True, fill=HEAD)


def value_f(w, g, extra="0", ron=None, tn=None):
    """기본 케이스 현금흐름을 다른 WACC와 성장률로 다시 할인하는 식."""
    cf = [X("DCF", "cf", 0, j, abs_=True) for j in F1]
    n = [X("DCF", "n", 0, j, abs_=True) for j in F1]
    pv = "+".join(f"{a}/(1+{w})^{t}" for a, t in zip(cf, n))
    ron = ron or CM["ronic"]
    nop = tn or f"{X('DCF','ebit',0,7,abs_=True)}*(1-{CM['tax']})"
    tv = f"{nop}*(1+{g})*(1-{g}/{ron})/({w}-{g})/(1+{w})^{n[-1]}"
    rest = f"({X('DCF','eq',0,0,abs_=True)}-{X('DCF','ev',0,0,abs_=True)})"
    return f"=({pv}+{tv}+{rest}+{extra})*10000/{X('DCF','ns',0,0,abs_=True)}"


for i, dw in enumerate((-.01, -.005, 0, .005, .01, .015), 1):
    put(CS, f"B{r + i}", f"={WACC}+{dw}" if dw else f"={WACC}", P2, bold=True, align="left")
    for j in range(5):
        c = L(3 + j)
        put(CS, f"{c}{r + i}", value_f(f"$B{r + i}", f"{c}${r}"), N0, fill=KEY if dw == 0 and j == 2 else None)
for i in range(24, 29):
    put(WA, f"F{i}", value_f(f"$E{i}", CM["tg"]), N0)
r += 8
section(CS, r, "영구구간, 우발부채, 현금 기준 민감도")
r += 1
head(CS, r, ["항목", "", "", "", "", "주당 가치 (원)", "", "기본 대비", "", "설명"])
OS = {}
AE = lambda j: X("Costs", "ae", 0, j, abs_=True)
NN = lambda j: X("DCF", "n", 0, j, abs_=True)
fire = lambda p: "-(" + "+".join(f"{p}*{AE(j)}*(1-{CM['tax']})/(1+{WACC})^{NN(j)}" for j in range(3, 8)) + f"+{p}*{AE(7)}*(1-{CM['tax']})*(1+{CM['tg']})/({WACC}-{CM['tg']})/(1+{WACC})^{NN(7)})"
itron_full = f"-{raw('balance_3q26','itron_usd','sep_2026')}*{fxv('usd_spot')}/{RAWREF[('unit','won','v')]}*(1-{CM['tax']})"
for k, lab, f, why in (("ronic_lo", "영구구간 투자수익률 15%", value_f(WACC, CM["tg"], ron="0.15"), "재투자율 13.3%"), ("ronic_w", "영구구간 투자수익률 = WACC", value_f(WACC, CM["tg"], ron=WACC), "신규투자가 초과이익을 내지 못하는 경우"), ("tm", "영구구간 영업이익률 2%p 하락", value_f(WACC, CM["tg"], tn=f"({X('DCF','ebit',0,7,abs_=True)}-0.02*{X('Revenue','rev',0,7,abs_=True)})*(1-{CM['tax']})"), "2031년 이익률이 유지되지 않는 경우"),
                       ("eoy", "영구가치를 연말 기준으로 할인", value_f(WACC, CM["tg"], extra=f"(-{X('DCF','ptv',0,0,abs_=True)}*(1-1/(1+{WACC})^0.5))"), "기중 할인 대신 2031년 말 시점 할인계수 적용"), ("itron", "Itron 소송 청구액 전액 부담", value_f(WACC, CM["tg"], extra=f"({itron_full})"), "793만 달러, 세후 (D1, N3)"),
                       ("fire", "대형 화재 기대손실 (연 3%, 1년치 이익)", value_f(WACC, CM["tg"], extra=f"({fire('0.03')})"), "2017년 전소 1회를 약 35년에 1회로 본 단순 계산. 근거가 약해 기본에서 제외"), ("opc", "영업 필요현금 = 2027E 매출 5%", value_f(WACC, CM["tg"], extra=f"(-0.05*{X('Revenue','rev',0,3,abs_=True)})"), "금융자산 일부를 운영자금으로 보는 경우")):
    r += 1
    put(CS, f"B{r}", lab)
    put(CS, f"G{r}", f, N0, bold=True)
    put(CS, f"I{r}", f"=G{r}-$K$6", N0)
    note(CS, f"K{r}", why)
    OS[k] = f"Cases!$G${r}"
r += 2
section(CS, r, "현재 주가에 필요한 조건")
r += 1
k6 = "$K$6"
IM = {}
for k, lab, f, fm in (("fx50", "환율 50원당 주당 가치", f"=(K{CR['fx1440']}-K{CR['fx1240']})/4", N0), ("fxneed", "기준주가에 필요한 환율 (다른 가정 유지)", f"={X('Revenue','p_fx',0,0)}+({PX}-{k6})/((K{CR['fx1440']}-K{CR['fx1240']})/200)", N0), ("mneed", "기준주가에 필요한 기존 사업 이익률 상승", f"=({PX}-{k6})/(K{CR['m_up']}-{k6})*0.02", P1), ("gneed", "기준주가에 필요한 기존 사업 성장률 상승", f"=({PX}-{k6})/(K{CR['g_up']}-{k6})*0.02", P1)):
    put(CS, f"B{r}", lab)
    put(CS, f"G{r}", f, fm, bold=True)
    IM[k] = f"Cases!$G${r}"
    r += 1
r += 1
section(CS, r, "3년 보유수익률 (연환산, 날짜별 현금흐름 XIRR)")
r += 1
note(CS, f"B{r}", "기준주가에 매수, 매년 4월 15일 배당 수령, 2029년 12월 22일 그해 예상 EPS × 배수로 매도. 세금과 거래비용 제외")
r += 1
IRR0 = r
head(CS, r, ["날짜", "", "", ""] + ["기본", "약세", "강세"])
dates = [f"={CM['price_date']}", dt.date(2027, 4, 15), dt.date(2028, 4, 15), dt.date(2029, 4, 15), dt.date(2029, 12, 22)]
mults = (10, 12, 15, 18)
blk = r + 1
IRR = {}
for m in mults:
    put(CS, f"B{blk}", f"매도 배수 {m}배")
    put(CS, f"E{blk}", m, X1, "input")
    top = blk
    for q, d_ in enumerate(dates):
        rr = blk + 1 + q
        put(CS, f"B{rr}", d_, DT, "input" if not isinstance(d_, str) else None, align="left", size=9)
        for ci, c in enumerate("FGH"):
            f = f"=-{PX}" if q == 0 else f"={X('Costs','dps',ci,q+1)}" if q < 4 else f"={X('Costs','eps',ci,5)}*$E${top}"
            put(CS, f"{c}{rr}", f, N0, size=9)
    for c in "FGH":
        put(CS, f"{c}{top}", f"=XIRR({c}{top+1}:{c}{top+5},$B{top+1}:$B{top+5})", P1, bold=True)
    IRR[m] = top
    blk += 7
r = blk

# ------------------------------------------------------------------ NewBiz
NBK = CASES.index(next(c for c in CASES if c[0] == "noexp"))
NB0 = CASES.index(next(c for c in CASES if c[0] == "nb0"))
section(NB, 4, "1. 투자 계획 대사")
head(NB, 5, ["억원", "계획", "모델 반영", "차이", "", "", "", "", "설명"])
exp = lambda j: X("CAPEX_DA", "exp", 0, j)
for i, (lab, pl, f, why) in enumerate((("2026~2027년", 750, f"={CM['exp_done']}+{exp(1)}+{exp(3)}", "연간 계획 대비 집행률이 낮아 이연"), ("2028~2029년", 300, f"={exp(4)}+{exp(5)}", "앞 구간 이연분 포함"), ("2030~2031년", 170, f"={exp(6)}+{exp(7)}", "")), 6):
    put(NB, f"B{i}", lab)
    put(NB, f"C{i}", pl, N0, "input")
    put(NB, f"D{i}", f, N0)
    put(NB, f"E{i}", f"=D{i}-C{i}", N0)
    put(NB, f"J{i}", why, size=9)
put(NB, "B9", "합계", bold=True)
for c in "CDE":
    put(NB, f"{c}9", f"=SUM({c}6:{c}8)", N0, bold=True)
note(NB, "J9", "회사 계획 1,220억원 (N1)")
for i, (lab, f, fm, why) in enumerate((("2026년 설비투자 계획 (공시)", "=" + raw("balance_3q26", "capex_plan_2026", "sep_2026", "won"), N0, "유지보수 포함 전체 계획 (D1)"), ("2026년 1~9월 유형자산 취득", f"={h('i_capex')}", N0, "D1"), ("집행률", "=C11/C10", P1, "")), 10):
    put(NB, f"B{i}", lab)
    put(NB, f"C{i}", f, fm)
    put(NB, f"J{i}", why, size=9)
section(NB, 14, "2. 투자 실행과 미실행의 현금흐름 차이 (기본)")
head(NB, 15, ["억원", "4Q26E", "2027E", "2028E", "2029E", "2030E", "2031E", "2032년 이후"], fills=[HEAD] + [EST] * 7)
inc = [("nr", "신사업 매출", lambda j: f"={X('Revenue','nb',0,j)}"), ("ni", "영업이익 차이", lambda j: f"={X('DCF','ebit',0,j)}-{X('DCF','ebit',NBK,j)}"), ("nx", "증설 CAPEX", lambda j: f"=-{X('CAPEX_DA','exp',0,j)}"), ("nf", "잉여현금흐름 차이", lambda j: f"={X('DCF','fcff',0,j)}-{X('DCF','fcff',NBK,j)}"), ("np", "현재가치 차이", lambda j: f"={X('DCF','cf',0,j)}*{X('DCF','df',0,j)}-{X('DCF','cf',NBK,j)}*{X('DCF','df',NBK,j)}")]
NR = {}
for i, (k, lab, f) in enumerate(inc, 16):
    put(NB, f"B{i}", lab, bold=k == "np")
    for q, j in enumerate(F1):
        put(NB, f"{L(3 + q)}{i}", f(j), N0)
    NR[k] = i
put(NB, f"I{NR['np']}", f"={X('DCF','ptv',0,0)}-{X('DCF','ptv',NBK,0)}", N0)
put(NB, f"I{NR['nf']}", f"={X('DCF','tv',0,0)}-{X('DCF','tv',NBK,0)}", N0)
note(NB, f"J{NR['nf']}", "2032년 이후는 영구가치 차이")
put(NB, "B22", "순현재가치 합계", bold=True)
put(NB, "C22", f"=SUM(C{NR['np']}:I{NR['np']})+({X('DCF','roll',0,0)}-{X('DCF','roll',NBK,0)})", N0, bold=True)
note(NB, "J22", "4Q26 현금흐름 중 평가기준일 이전분 차이 포함")
put(NB, "B23", "주당 (원)")
put(NB, "C23", f"=C22*10000/{X('DCF','ns',0,0)}", N0)
put(NB, "B24", "주당 가치 차이와 대사 (0이어야 함)")
put(NB, "C24", f"=C23-(Cases!K{CR['base']}-Cases!K{CR['noexp']})", N1)
section(NB, 26, "3. 손익분기 매출")
for i, (k, lab, f, fm, why) in enumerate((("v_no", "증설 미실행 주당 가치 (원)", f"=Cases!K{CR['noexp']}", N0, "기집행액은 매몰원가로 두 경우에 같음"), ("v_0", "투자 후 매출이 없을 때 (원)", f"=Cases!K{CR['nb0']}", N0, "투자 규모만큼 가치 감소"), ("v_b", "기본 추정 (원)", f"=Cases!K{CR['base']}", N0, ""), ("mult", "손익분기 배율 (기본 추정 매출 대비)", "=(C27-C28)/(C29-C28)", '0.00"배"', "신사업 가치는 매출 배율에 비례하므로 두 점으로 계산"), ("r31", "손익분기 2031E 매출 (억원)", f"=C30*{X('Revenue','nb',0,7)}", N0, "이익률과 투자 시점은 기본 추정과 같다는 조건"), ("r31b", "기본 추정 2031E 매출 (억원)", f"={X('Revenue','nb',0,7)}", N0, "공시 목표 660억원을 1년 늦게 달성"), ("tgt", "회사 IR 목표 합계 (억원)", ext("drone_tgt")+"+"+ext("cap_tgt")[1:], N0, "드론용 1,300억원 + 커패시터 2,000억원, 달성 시점은 제시하지 않음 (N2)"), ("cov", "손익분기 / IR 목표", "=C31/C33", P1, "")), 27):
    put(NB, f"B{i}", lab, bold=k == "r31")
    put(NB, f"C{i}", f, fm, "input" if not isinstance(f, str) else None, bold=k == "r31")
    put(NB, f"J{i}", why, size=9)
section(NB, 36, "4. 이익률과 매출 조합별 손익분기 (2031E 이익률이 달라질 때)")
head(NB, 37, ["2031E 상각 전 이익률", "손익분기 매출 (억원)", "기본 추정 대비"])
# 매출 배율당 가치 = 이익 부분(이익률에 비례) + 운전자본 부분(이익률과 무관)
wc = "-(" + "+".join(f"({X('NWC', 'dn', 0, j)}-{X('NWC', 'dn', NB0, j)})*{X('DCF', 'df', 0, j)}" for j in range(3, 8)) + f")*10000/{X('DCF', 'ns', 0, 0)}"
put(NB, "B42", "매출 배율당 운전자본 효과 (주당 원)", size=9)
put(NB, "C42", "=" + wc, N0, size=9)
mb = AYX("new_margin", 0, 7)
for i, m in enumerate((.20, .24, .28, .32), 38):
    put(NB, f"B{i}", m, P1, "input", align="left")
    put(NB, f"C{i}", f"=(C$27-C$28)/((C$29-C$28-C$42)*B{i}/{mb}+C$42)*C$32", N0)
    put(NB, f"D{i}", f"=C{i}/C$32", '0.00"배"')
note(NB, "J38", "모든 연도의 이익률이 같은 비율로 바뀌는 경우")

# ------------------------------------------------------------------ Comps
section(CP, 4, "1. 상장 비교기업")
head(CP, 5, ["기업", "주가 기준일", "겹치는 사업", "기존 주가", "기준 주가", "시가총액", "EV", "매출 (TTM)", "EBITDA (TTM)", "매출총이익률", "영업이익률", "ROE", "ROIC", "EV/EBITDA", "EV/매출", "P/E"])
for i, t in enumerate(pk, 6):
    pr = lambda c, t=t: raw("peers", t, c)
    put(CP, f"B{i}", "=" + pr("company"))
    put(CP, f"C{i}", "=" + pr("price_date"), align="center", size=9)
    put(CP, f"D{i}", "=" + pr("overlap"), size=9)
    put(CP, f"E{i}", "=" + pr("stat_price"), N2)
    put(CP, f"F{i}", "=" + pr("price"), N2)
    put(CP, f"G{i}", f"={pr('market_cap')}*F{i}/E{i}", N0)
    put(CP, f"H{i}", f"=G{i}+{pr('ev')}-{pr('market_cap')}", N0)
    put(CP, f"I{i}", "=" + pr("revenue_ttm"), N0)
    put(CP, f"J{i}", f"={pr('ev')}/{pr('ev_ebitda')}", N0)
    for c, k in zip("KLMN", ("gross_margin", "op_margin", "roe", "roic")):
        put(CP, f"{c}{i}", "=" + pr(k), P1)
    put(CP, f"O{i}", f"=H{i}/J{i}", X1)
    put(CP, f"P{i}", f"=H{i}/I{i}", '0.00"배"')
    if not pd.isna(D["peers"].pe[i - 6]):
        put(CP, f"Q{i}", f"={pr('pe')}*F{i}/E{i}", X1)
put(CP, "B10", "상장 3사 중앙값 (Ultralife 제외)", bold=True)
for c, fm in zip("KLMNOPQ", (P1, P1, P1, P1, X1, '0.00"배"', X1)):
    put(CP, f"{c}10", f"=MEDIAN({c}6:{c}8)", fm, bold=True)
put(CP, "B11", "비츠로셀 (최근 12개월, 억원)", bold=True)
put(CP, "C11", f"={CM['price_date']}", DT, align="center", size=9)
put(CP, "F11", f"={PX}", N0)
put(CP, "G11", f"=F11*{SHO}/{RAWREF[('unit','won','v')]}", N0)
put(CP, "H11", f"=G11-{X('DCF','nf',0,0)}", N0)
put(CP, "I11", f"={h('i_revenue','I')}", N0)
put(CP, "J11", f"={h('ttm_ebitda','I')}", N0)
put(CP, "K11", f"={h('i_gross_profit','I')}/I11", P1)
put(CP, "L11", f"={h('i_operating_income','I')}/I11", P1)
put(CP, "M11", f"={h('i_net_income','I')}/AVERAGE({h('b_equity','C')},{h('b_equity','D')})", P1)
put(CP, "N11", f"={h('i_operating_income','I')}*(1-{CM['tax']})/{X('CAPEX_DA','ic',0,0)}", P1)
put(CP, "O11", "=H11/J11", X1)
put(CP, "P11", "=H11/I11", '0.00"배"')
put(CP, "Q11", f"=G11/{h('i_net_income','I')}", X1)
for i, t in enumerate(("선정 기준: 염화티오닐 또는 방산용 특수전지를 실제로 생산하고 최근 12개월 재무가 공개된 회사. 직접 경쟁사 Saft와 Tadiran은 TotalEnergies 계열로 별도 재무가 없어 제외",
                       "Ultralife는 인수 발표 전 주가이며 매각이 진행 중이라 중앙값에서 제외하고 거래사례로 구분", "기존 주가는 배수를 확인한 날의 주가(P3). 시가총액과 EV를 기준 주가(P4)로 다시 계산하고 순부채는 그대로 유지", "비츠로셀 EV는 평가기준일로 이월한 순금융자산을 차감"), 12):
    note(CP, f"B{i}", t)
section(CP, 17, "2. 거래사례")
head(CP, 18, ["거래", "시점", "내용", "대상", "금액", "EBITDA", "배수", "프리미엄"])
put(CP, "B19", "EnerSys의 Ultralife 인수")
put(CP, "C19", "2026-10-27", align="center", size=9)
put(CP, "D19", "염화티오닐 전지, 발표 (P1)", size=9)
put(CP, "E19", "100%", align="right")
put(CP, "F19", ext("deal_ev"), N0)
put(CP, "G19", ext("deal_ebitda"), N1)
put(CP, "H19", "=F19/G19", X1)
note(CP, "J19", "백만 달러. 조정 EBITDA 기준. 경영권 프리미엄 포함")
put(CP, "I19", ext("deal_prem"), P1)
put(CP, "B20", "비츠로셀의 Innova 인수")
put(CP, "C20", "2025-10-01", align="center", size=9)
put(CP, "D20", "시추용 전지팩 (D1)", size=9)
put(CP, "E20", "100%", align="right")
put(CP, "F20", "=" + raw("balance_3q26", "innova_price", "sep_2026", "won"), N0)
put(CP, "G20", "=" + raw("balance_3q26", "innova_op_2025", "dec_2025", "won"), N1)
put(CP, "H20", "=F20/G20", X1)
note(CP, "J20", "억원. EBITDA가 없어 2025년 영업이익 기준")
section(CP, 22, "3. 비츠로셀 주당 가치 비교 (원)")
head(CP, 23, ["방법", "하단", "기준", "중간", "상단"])
sh1 = X("DCF", "ns", 0, 0)
nf1 = X("DCF", "nf", 0, 0)
FF = [("DCF, 약세에서 강세", f"=Cases!K{CR['bear']}", "시나리오", f"=Cases!K{CR['base']}", f"=Cases!K{CR['bull']}"),
      ("DCF, 환율 1,240원에서 1,440원", f"=Cases!K{CR['fx1240']}", "다른 가정 유지", f"=Cases!K{CR['base']}", f"=Cases!K{CR['fx1440']}"),
      ("비교기업 EV/EBITDA (최소에서 최대)", f"=(MIN(O6:O8)*J11+{nf1})*10000/{sh1}", "최근 12개월 EBITDA", f"=(O10*J11+{nf1})*10000/{sh1}", f"=(MAX(O6:O8)*J11+{nf1})*10000/{sh1}"),
      ("비교기업 P/E (최소에서 최대)", f"=MIN(Q6:Q8)*{X('Costs','eps',0,3)}", "2027E EPS", f"=Q10*{X('Costs','eps',0,3)}", f"=MAX(Q6:Q8)*{X('Costs','eps',0,3)}"),
      ("참고: Ultralife 거래배수 (경영권 포함)", f"=(H19*J11+{nf1})*10000/{sh1}", "소수지분 가치로 쓰지 않음", f"=(H19*J11+{nf1})*10000/{sh1}", f"=(H19*J11+{nf1})*10000/{sh1}")]
for i, (lab, lo, b_, mi, hi) in enumerate(FF, 24):
    put(CP, f"B{i}", lab)
    put(CP, f"C{i}", lo, N0)
    put(CP, f"D{i}", b_, size=9)
    put(CP, f"E{i}", mi, N0)
    put(CP, f"F{i}", hi, N0)
put(CP, "B30", "기준주가의 2027E P/E")
put(CP, "C30", f"={PX}/{X('Costs','eps',0,3)}", X1)
put(CP, "B31", "기준주가의 2027E EV/EBITDA")
put(CP, "C31", f"=H11/{X('Costs','ebitda',0,3)}", X1)
put(CP, "B32", "적정가치의 2027E P/E")
put(CP, "C32", f"=Cases!K{CR['base']}/{X('Costs','eps',0,3)}", X1)

# ------------------------------------------------------------------ Estimates
section(ES, 4, "1. 전망 비교")
head(ES, 5, ["기관", "작성일", "2026E 매출", "2026E 영업이익", "2027E 매출", "2027E 영업이익", "2027E EPS (원)", "설명"])
br = D["brokers"]
for i in range(len(br)):
    rr = 6 + i
    put(ES, f"B{rr}", "=" + raw("brokers", i, "broker"))
    put(ES, f"C{rr}", "=" + raw("brokers", i, "date"), align="center", size=9)
    for c, k in zip("DEFGH", ("rev26", "op26", "rev27", "op27", "eps27")):
        if not pd.isna(br[k][i]):
            put(ES, f"{c}{rr}", "=" + raw("brokers", i, k), N0)
        else:
            put(ES, f"{c}{rr}", "미확인" if k in ("rev27", "op27", "eps27") else "", align="right", size=9)
    put(ES, f"I{rr}", "=" + raw("brokers", i, "note"), size=9, wrap=True)
put(ES, "B11", "이 모델 (기본)", bold=True)
put(ES, "C11", f"={CM['val_date']}", DT, align="center", size=9)
for c, f in zip("DEFGH", (X("Revenue", "rev", 0, 2), X("Costs", "ebit", 0, 2), X("Revenue", "rev", 0, 3), X("Costs", "ebit", 0, 3), X("Costs", "eps", 0, 3))):
    put(ES, f"{c}11", "=" + f, N0, bold=True)
section(ES, 13, "2. 삼성증권 2026년 11월 13일 추정과 4Q26 차이")
head(ES, 14, ["억원", "삼성증권", "이 모델", "차이", "", "", "", "설명"])
for i, (lab, s_, m_) in enumerate((("4Q26E 매출", ext("sam_rev4"), X("Revenue", "rev", 0, 1)), ("4Q26E 영업이익", ext("sam_op4"), X("Costs", "ebit", 0, 1)), ("2026E 매출", "="+raw("brokers",0,"rev26"), X("Revenue", "rev", 0, 2)), ("2026E 영업이익", "="+raw("brokers",0,"op26"), X("Costs", "ebit", 0, 2))), 15):
    put(ES, f"B{i}", lab)
    put(ES, f"C{i}", s_, N0)
    put(ES, f"D{i}", "=" + m_, N0)
    put(ES, f"E{i}", f"=D{i}-C{i}", N0)
note(ES, "I15", "언론 인용 수치 (N6). 사업별 추정은 공개 자료에서 확인하지 못함")
section(ES, 20, "3. 삼성증권 2027년 추정 (원문 확인 시 입력)")
head(ES, 21, ["항목", "삼성증권", "이 모델", "차이"])
SAM = {}
for i, (k, lab, m_) in enumerate((("rev", "2027E 매출", X("Revenue", "rev", 0, 3)), ("op", "2027E 영업이익", X("Costs", "ebit", 0, 3)), ("eps", "2027E EPS (원)", X("Costs", "eps", 0, 3)), ("fx", "가정 환율 (원)", X("Revenue", "usd", 0, 3))), 22):
    put(ES, f"B{i}", lab)
    put(ES, f"C{i}", None, N0, "input", fill=KEY)
    put(ES, f"D{i}", "=" + m_, N0)
    put(ES, f"E{i}", f'=IF(C{i}="","입력 필요",D{i}-C{i})', N0)
note(ES, "I22", "11월 13일 보고서 링크가 만료돼 원문을 확인하지 못함. 노란 칸에 입력하면 아래 분해에 사용 가능")
section(ES, 27, "4. IBK투자증권 2027년 추정과의 차이 분해")
note(ES, "B28", "IBK는 7월 22일 발표로 사업별 추정을 공개한 가장 최근 원문. 환율 가정이 적혀 있지 않아 발표 달 평균 환율로 간주")
put(ES, "B29", "IBK 가정 환율 (추정, 원)")
put(ES, "C29", "=" + fxv("usd_jul"), N0)
head(ES, 30, ["매출 (억원)", "IBK 2027E", "이 모델", "차이", "환율 효과", "물량과 수주 차이", "", "설명"])
seg = D["ibk_segments"]
Fk = f"({X('Revenue','usd',0,3)}/{B['fx9']}-1)"
Fi = f"($C$29/{B['fx9']}-1)"
sgw = {"g": lambda g: f"{X('Revenue','r_' + g, 0, 3)}-{X('Revenue','v_' + g, 0, 3)}*(1+Base_Year!$G${GB[g]}*{Fi})"}
why = {"스마트그리드": "IBK는 7.9% 성장, 이 모델은 1~9월 실제 성장 1%를 근거로 3%", "에너지": "IBK는 13% 성장, 이 모델은 경쟁사 화재 대체 수요의 둔화 반영", "방산": "IBK는 36% 성장. 열전지 증설과 인도 수주를 더 빠르게 반영", "기타": "IBK 278억원의 세부 내역은 비공개"}
for i, rec in enumerate(seg.itertuples(index=False), 31):
    ks = rec.model_groups.split(";")
    mod, fxe = [], []
    for g in ks:
        if g in GK:
            mod.append(X("Revenue", "r_" + g, 0, 3))
            fxe.append(sgw["g"](g))
        elif g == "innova":
            mod.append(X("Revenue", "inn", 0, 3))
            fxe.append(f"{X('Revenue','inn',0,3)}*(1-$C$29/{X('Revenue','usd',0,3)})")
        elif g == "elim":
            mod.append(X("Revenue", "elim", 0, 3))
            fxe.append(f"{X('Revenue','elim',0,3)}*(1-$C$29/{X('Revenue','usd',0,3)})")
        else:
            mod.append(X("Revenue", "nb", 0, 3))
    put(ES, f"B{i}", "=" + raw("ibk_segments", rec.segment, "segment"))
    put(ES, f"C{i}", "=" + raw("ibk_segments", rec.segment, "fy2027"), N0)
    put(ES, f"D{i}", "=" + "+".join(mod), N0)
    put(ES, f"E{i}", f"=D{i}-C{i}", N0)
    put(ES, f"F{i}", "=" + "+".join(fxe), N0)
    put(ES, f"G{i}", f"=E{i}-F{i}", N0)
    put(ES, f"I{i}", why[rec.segment], size=9, wrap=True)
put(ES, "B35", "합계", bold=True)
for c in "CDEFG":
    put(ES, f"{c}35", f"=SUM({c}31:{c}34)", N0, bold=True)
head(ES, 37, ["영업이익 (억원)", "금액", "", "", "", "", "", "계산"])
IK = 2
ibk = lambda k: raw("brokers", IK, k)
im = f"({ibk('op27')}/{ibk('rev27')})"
fxop = f"(Cases!O{CR['base']}-Cases!O{CR['fx1440']})/(1440-{X('Revenue','usd',0,3)})*(C29-{X('Revenue','usd',0,3)})"
for i, (lab, f, t) in enumerate((("IBK 2027E 영업이익", "=" + ibk("op27"), "매출 3,729억원, 영업이익률 27.5%"), ("환율 효과", "=" + fxop, "Cases 시트의 환율 민감도를 IBK 가정 환율까지 적용. 매출 감소와 재료비 감소를 함께 반영"),
                                 ("물량과 수주 차이", f"=G35*(1-({ibk('cogs27')}*0.7)/{ibk('rev27')})", "매출 차이 × 공헌이익률. IBK 매출원가의 70%를 변동비로 간주한 작성자 가정"), ("비용 구조와 판관비 차이", "=C42-C38-C39-C40", "나머지. 이 모델은 1~9월 실제 원가 구조와 낮은 판관비율을 사용"), ("이 모델 2027E 영업이익", f"={X('Costs','ebit',0,3)}", "")), 38):
    put(ES, f"B{i}", lab, bold=i in (38, 42))
    put(ES, f"C{i}", f, N0, bold=i in (38, 42))
    put(ES, f"I{i}", t, size=9, wrap=True)
head(ES, 44, ["비율", "IBK 2027E", "이 모델", "차이"])
for i, (lab, a_, b_) in enumerate((("매출원가율", f"={ibk('cogs27')}/{ibk('rev27')}", X("Costs", "cr", 0, 3)), ("판관비율", f"={ibk('sga27')}/{ibk('rev27')}", X("Costs", "sr", 0, 3)), ("영업이익률", f"={im}", X("Costs", "opm", 0, 3))), 45):
    put(ES, f"B{i}", lab)
    put(ES, f"C{i}", a_, P1)
    put(ES, f"D{i}", "=" + b_, P1)
    put(ES, f"E{i}", f"=D{i}-C{i}", P1)
put(ES, "B48", "EPS (원)")
put(ES, "C48", "=" + ibk("eps27"), N0)
put(ES, "D48", f"={X('Costs','eps',0,3)}", N0)
put(ES, "E48", "=D48-C48", N0)

section(ES, 50, "5. 2026E에서 2027E로 영업이익 변화 요인")
head(ES, 51, ["영업이익 (억원)", "금액", "", "", "", "", "", "계산"])
_sl = f"(Cases!O{CR['fx1440']}-Cases!O{CR['fx1240']})/200"
for i, (lab, f, t) in enumerate((("2026E 영업이익", f"={X('Costs','ebit',0,2)}", ""), ("일회성 퇴직금 소멸", f"={CM['severance']}", "2Q26 비용"), ("물량 증가와 인건비 등", "=C57-C52-C53-C55-C56", "나머지. 물량 기여에서 임금과 경비 증가를 뺀 값"),
                                 ("환율", f"=({X('Revenue','usd',0,3)}-{X('Revenue','usd',0,2)})*{_sl}", "2026년 평균 환율에서 2027년 가정 환율로 하락. Cases의 환율 민감도 적용"), ("상각비와 신사업 준비비용", f"=-({X('CAPEX_DA','da',0,3)}-{X('CAPEX_DA','da',0,2)})+{X('Costs','ne',0,3)}", "증설 자산 상각과 초기 가동비용"), ("2027E 영업이익", f"={X('Costs','ebit',0,3)}", "")), 52):
    put(ES, f"B{i}", lab, bold=i in (52, 57))
    put(ES, f"C{i}", f, N0, bold=i in (52, 57))
    put(ES, f"I{i}", t, size=9, wrap=True)

# ------------------------------------------------------------------ Change_Log
bj = ROOT / "data" / "bridge.json"
head(CL, 4, ["단계", "주당 가치 (원)", "변화 (원)", "내용"])
BR = json.loads(bj.read_text(encoding="utf-8")) if bj.exists() else []
for i, (lab, v, t) in enumerate(BR, 5):
    last = i == 4 + len(BR)
    put(CL, f"B{i}", lab, bold=i == 5 or last)
    put(CL, f"C{i}", f"=Cases!K{CR['base']}" if last else v, N0, None if last else "input", bold=i == 5 or last)
    if i > 5:
        put(CL, f"D{i}", f"=C{i}-C{i-1}", N0)
    put(CL, f"E{i}", t, size=9, wrap=True)
    CL.row_dimensions[i].height = 30

# ------------------------------------------------------------------ Checks
head(CK, 4, ["항목", "값 1", "값 2", "차이", "결과", "의미"])
r0 = lambda k, sh_="Costs", j=0: X(sh_, k, 0, j)
ALLB = range(NC)
checks = [("1~9월 매출: 모델 = 공시", "=" + r0("rev", "Revenue"), f"={h('i_revenue')}", .5, "제품, Innova, 연결 제거 합계"), ("1~9월 영업이익: 모델 = 공시", "=" + r0("ebit"), f"={h('i_operating_income')}", .5, "비용 구조 합계가 공시와 일치"), ("1~9월 매출원가: 모델 = 공시", "=" + r0("cogs"), f"={h('i_cogs')}", .5, ""), ("1~9월 판관비: 모델 = 공시", "=" + r0("sga"), f"={h('i_sga')}", .5, ""), ("1~9월 순이익: 모델 = 공시", "=" + r0("ni"), f"={h('i_net_income')}", .5, ""), ("1~9월 EPS: 모델 = 공시 961원", "=" + r0("eps"), ext("eps9"), 1, "가중평균 유통주식 수 기준"),
          ("성격별 비용 합계 = 매출원가 + 판관비", f"={B['cost_tot']}", f"={h('i_cogs')}+{h('i_sga')}", .5, "연결 주석 29와 손익계산서"), ("2025년 성격별 비용 합계 = 매출 - 영업이익", f"={h('n_total','D')}", f"={h('revenue','G')}-{h('operating_income','G')}", 1, "사업보고서 주석 31과 연간 손익"), ("영업외손익 분해 합계 = 공시", f"={h('no_sum','C')}", f"={h('i_nonop','C')}", .5, "주석 30, 31"), ("별도 매출 합계 (2025) = 제품 합계", f"=Base_Year!C{GT}", f"=SUM(Revenue!F{SPEC['Revenue']['r_' + GK[0]]}:F{SPEC['Revenue']['r_' + GK[-1]]})", .1, ""),
          ("유형자산 변동: 기초 + 증감 = 기말", "=SUMPRODUCT(" + RAWREF[("ppe", "land", "open")] + ":" + RAWREF[("ppe", "cip", "other")].replace("Raw_Data!", "") + "*1)", "=SUM(" + RAWREF[("ppe", "land", "close")] + ":" + RAWREF[("ppe", "cip", "close")].replace("Raw_Data!", "") + ")", 5, "천원. 연결 주석 15"),
          ("증설 CAPEX 합계 = 계획 1,220억원", f"={X('CAPEX_DA','cum',0,7)}", f"={CM['exp_plan']}", .5, "기집행 + 잔여"), ("인수 무형자산 상각 합계 = 9월 말 잔액", f"={X('CAPEX_DA','ppa',0,1)}+SUM({X('CAPEX_DA','ppa',0,3)}:{X('CAPEX_DA','ppa',0,7).split('!')[1]})", f"={B['ppa_left']}", .1, "중복 가산 없음"), ("기존 자산 상각 합계 ≤ 9월 말 장부금액", f"={X('CAPEX_DA','dx',0,1)}+SUM({X('CAPEX_DA','dx',0,3)}:{X('CAPEX_DA','dx',0,7).split('!')[1]})", "=(" + "+".join(raw("ppe", k, "close") for k in DK) + f")/{ck}", "le", "과대 상각 방지"),
          ("현재가치 합계 + 영구가치 = 영업가치", f"={X('DCF','spv',0,0)}+{X('DCF','ptv',0,0)}", f"={X('DCF','ev',0,0)}", .01, ""), ("민감도 표 중앙값 = 기본 주당 가치", f"=Cases!E{SENS + 3}", f"=Cases!K{CR['base']}", 1, "두 경로로 계산"), ("신사업 순현재가치 = 케이스 차이", "=NewBiz!C24", "=0", 1, "주당 원"), ("4Q26 할인 대상 비율 + 이월 비율 = 100%", f"={X('DCF','d1',0,0)}+{X('DCF','d2',0,0)}", "=DATE(2026,12,31)-DATE(2026,9,30)", 0, "일수"), ("약세 < 기본 < 강세", f"=IF(AND(Cases!K{CR['bear']}<Cases!K{CR['base']},Cases!K{CR['base']}<Cases!K{CR['bull']}),1,0)", "=1", 0, ""), ("환율 상승 시 가치 상승 (단조성)", f"=IF(AND(Cases!K{CR['fx1240']}<Cases!K{CR['fx1290']},Cases!K{CR['fx1290']}<Cases!K{CR['base']},Cases!K{CR['base']}<Cases!K{CR['fx1390']},Cases!K{CR['fx1390']}<Cases!K{CR['fx1440']}),1,0)", "=1", 0, ""),
          ("비중 합계: 매출원가율 + 판관비율 + 영업이익률", f"={X('Costs','cr',0,3)}+{X('Costs','sr',0,3)}+{X('Costs','opm',0,3)}", "=1", .0001, "2027E"), ("주가 기준일 = 평가기준일", f"={CM['price_date']}", f"={CM['val_date']}", 0, ""), ("재무정보 기준일 ≤ 평가기준일", f"={CM['bs_date']}", f"={CM['val_date']}", "le", ""), ("원가 구조 사후 검증 오차 5% 이내", f"=ABS({B['back_err']})", "=0.05", "le", "2025년 1~9월 영업이익 재현"), ("IBK 매출 분해 합계 = 추정 매출", "=Estimates!C35", "=" + ibk("rev27"), 1, ""), ("영업이익 차이 분해 합계", "=SUM(Estimates!C38:C41)", "=Estimates!C42", .5, "")]
for i, (lab, a_, b_, tol, t) in enumerate(checks, 5):
    dts = "기준일" in lab
    put(CK, f"B{i}", lab)
    put(CK, f"C{i}", a_, DT if dts else N2)
    put(CK, f"D{i}", b_, DT if dts else N2)
    put(CK, f"E{i}", f"=C{i}-D{i}", '#,##0.00;(#,##0.00);0.00')
    put(CK, f"F{i}", f'=IF(C{i}<=D{i}+0.01,"통과","확인")' if tol == "le" else f'=IF(ABS(E{i})<={tol},"통과","확인")', align="center", bold=True)
    put(CK, f"G{i}", t, size=9)
last = 4 + len(checks)
put(CK, f"B{last + 2}", "전체 결과", bold=True)
put(CK, f"F{last + 2}", f'=IF(COUNTIF(F5:F{last},"통과")={len(checks)},"모두 통과","확인 필요")', align="center", bold=True)
CHK = f"Checks!$F${last + 2}"
CK.conditional_formatting.add(f"F5:F{last + 2}", FormulaRule(formula=[f'ISNUMBER(SEARCH("통과",F5))'], fill=PatternFill("solid", bgColor="C6EFCE")))
CK.conditional_formatting.add(f"F5:F{last + 2}", FormulaRule(formula=[f'ISNUMBER(SEARCH("확인",F5))'], fill=PatternFill("solid", bgColor="FFC7CE")))
CK.freeze_panes = "B5"

# ------------------------------------------------------------------ Summary
put(SUM, "B4", "투자판단", bold=True)
rate = f'=IF(C6>=15%,"긍정",IF(C6<=-15%,"부정","중립"))'
S = {}
for i, (k, lab, f, fm) in enumerate((("val", "적정가치 (원, 백원 단위)", f"=ROUND(Cases!K{CR['base']},-2)", N0), ("up", "기준주가 대비", f"=C5/C7-1", P1), ("px", "기준주가 (원)", f"={PX}", N0), ("rate", "투자의견", rate, None), ("vd", "평가기준일 = 주가 기준일", f"={CM['val_date']}", DT), ("bd", "재무정보 기준일", f"={CM['bs_date']}", DT), ("chk", "모델 검증", f"={CHK}", None)), 5):
    put(SUM, f"B{i}", lab)
    put(SUM, f"C{i}", f, fm, bold=k in ("val", "rate", "up"), align="right", fill=KEY if k == "val" else None)
    S[k] = i
note(SUM, "B12", "표시 기준: 반올림한 적정가치 ÷ 기준주가 - 1. 의견 구분은 ±15%")
for i, (lab, f, fm) in enumerate((("약세 (원)", f"=ROUND(Cases!K{CR['bear']},-2)", N0), ("강세 (원)", f"=ROUND(Cases!K{CR['bull']},-2)", N0), ("WACC", f"={WACC}", P2), ("영구성장률", f"={CM['tg']}", P1), ("영업가치", f"={X('DCF','ev',0,0)}", N0), ("순금융자산", f"={X('DCF','nf',0,0)}", N0), ("주주가치", f"={X('DCF','eq',0,0)}", N0)), 5):
    put(SUM, f"G{i}", lab)
    put(SUM, f"I{i}", f, fm, bold=True)
section(SUM, 13, "실적과 전망 (기본)")
head(SUM, 14, ["억원, 원", "2024A", "2025A", "2026E", "2027E", "2028E", "2029E", "2030E", "2031E"], fills=[HEAD, ACT, ACT] + [EST] * 6)
OUTR = {}
for i, (k, lab, sh_, key, fm) in enumerate((("rev", "매출", "Costs", "rev", N0), ("yoy", "증가율", "Revenue", "yoy", P1), ("ebit", "영업이익", "Costs", "ebit", N0), ("opm", "영업이익률", "Costs", "opm", P1), ("ebitda", "EBITDA", "Costs", "ebitda", N0), ("ni", "순이익", "Costs", "ni", N0), ("eps", "EPS (원)", "Costs", "eps", N0), ("roe", "ROE", "Costs", "roe", P1), ("capex", "CAPEX", "CAPEX_DA", "tot", N0), ("dn", "순운전자본 증가", "NWC", "dn", N0), ("fcff", "잉여현금흐름", "DCF", "fcff", N0), ("dps", "주당 배당금 (원)", "Costs", "dps", N0)), 15):
    put(SUM, f"B{i}", lab, bold=k in ("rev", "ebit", "eps"))
    if key not in ("dn", "fcff", "dps"):
        put(SUM, f"C{i}", f"={sh_}!E{SPEC[sh_][key]}", fm)
        put(SUM, f"D{i}", f"={sh_}!F{SPEC[sh_][key]}", fm)
    for q, j in enumerate(range(2, 8)):
        if key in ("dn", "fcff") and j == 2:
            continue
        put(SUM, f"{L(5 + q)}{i}", f"={X(sh_, key, 0, j)}", fm, bold=k in ("rev", "ebit", "eps"), left=q == 0)
    OUTR[k] = i
put(SUM, "B27", "P/E (기준주가, 배)")
for c in "CDEFGHIJ":
    put(SUM, f"{c}27", f"=$C$7/{c}{OUTR['eps']}", X1, left=c == "E")
section(SUM, 29, "주요 민감도 (주당 원)")
head(SUM, 30, ["조건", "주당 가치", "기본 대비", "기준주가 대비"])
for i, k in enumerate(("fx1240", "fx1440", "m_dn", "m_up", "g_dn", "g_up", "nb0", "noexp", "nb3300", "um50"), 31):
    put(SUM, f"B{i}", f"=Cases!B{CR[k]}", kind="calc")
    for c, s_, fm in (("C", "K", N0), ("D", "L", N0), ("E", "M", P1)):
        put(SUM, f"{c}{i}", f"=Cases!{s_}{CR[k]}", fm)
section(SUM, 42, "시트 안내")
for i, (t, d_) in enumerate((("Cases", "시나리오와 민감도 조건, 보유수익률"), ("Assumptions", "모든 가정, 구분(공시, 외부, 작성자), 근거"), ("Revenue, Costs, CAPEX_DA, NWC, DCF", "항목별 추정. 같은 행에 기본, 약세, 강세가 나란히 있고 민감도는 접힌 열"), ("NewBiz, WACC, Comps, Estimates", "신사업 손익분기, 할인율, 상대가치, 외부 전망 비교"), ("Base_Year, Hist, Raw_Data, Sources", "추정 출발점, 과거 재무, 원자료, 출처"), ("Change_Log, Checks", "이전 모델과의 차이, 검증")), 43):
    put(SUM, f"B{i}", t, bold=True)
    note(SUM, f"D{i}", d_)
section(SUM, 50, "표기")
for i, (t, kind, fl, d_) in enumerate((("파란 글씨", "input", None, "직접 입력한 값"), ("검은 글씨", "calc", None, "같은 시트 안의 수식"), ("초록 글씨", "link", None, "다른 시트를 참조하는 수식"), ("노란 배경", "calc", KEY, "가치 영향이 큰 가정과 입력 칸"), ("회색 머리글", "calc", ACT, "실적"), ("연노랑 머리글", "calc", EST, "추정")), 51):
    put(SUM, f"B{i}", t, kind=kind, fill=fl)
    note(SUM, f"D{i}", d_)
note(SUM, "B58", "외부 파일 연결 없음. 예: Cases 시트의 사용자 지정 행에서 환율을 1,400으로 바꾸면 해당 행의 주당 가치와 접힌 마지막 블록이 갱신됨")
note(SUM, "B59", "학습 목적의 분석이며 투자 권유가 아님")

ORDER = ["Summary", "Cases", "Assumptions", "Revenue", "Costs", "CAPEX_DA", "NWC", "DCF", "NewBiz", "WACC", "Comps", "Estimates", "Base_Year", "Hist", "Raw_Data", "Sources", "Change_Log", "Checks"]
wb._sheets = [wb[n] for n in ORDER]
wb.properties.creator = "임민하"
wb.properties.title = "비츠로셀 재무모델"
wb.calculation.fullCalcOnLoad = True
OUT.parent.mkdir(exist_ok=True)
wb.save(OUT)
for ws in (RV, CO, CX, NW, DC):
    ws.print_area = f"B1:O{ws.max_row}"
MAP = dict(RAW={f"{a}|{b}|{c}": v.replace("Raw_Data!", "").replace("$", "") for (a, b, c), v in RAWREF.items()}, SPEC=SPEC, CASES={k: i for i, (k, *_) in enumerate(CASES)}, CR=CR, H=H, B={k: v.split("!")[1].replace("$", "") for k, v in B.items()}, CM={k: v.split("!")[1].replace("$", "") for k, v in CM.items()}, AY=AY, GB=GB, GT=GT, WR=WR, OS={k: v.split("!")[1].replace("$", "") for k, v in OS.items()}, IM={k: v.split("!")[1].replace("$", "") for k, v in IM.items()}, IRR=IRR, SENS=SENS, NR=NR, S=S, OUTR=OUTR, W0=W0, WB=WB, CHK=last + 2, NBR=len(BR))
(ROOT / "model" / "cell_map.json").write_text(json.dumps(MAP, ensure_ascii=False))
print("저장:", OUT, "검증", len(checks))
