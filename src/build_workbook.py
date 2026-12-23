"""data/ 의 원자료와 가정을 읽어 수식이 연결된 Excel 모델을 만든다."""
from __future__ import annotations
import json
from pathlib import Path
import pandas as pd
from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parents[1]
RAW = ROOT / "data" / "raw"
OUT = ROOT / "model" / "Vitzrocell_Financial_Model.xlsx"
A = json.loads((ROOT / "data" / "assumptions.json").read_text(encoding="utf-8"))
isq = pd.read_csv(RAW / "dart_3q26.csv")
bs = pd.read_csv(RAW / "balance_3q26.csv")
ps = pd.read_csv(RAW / "product_sales.csv")
qt = pd.read_csv(RAW / "quarterly.csv")
an = pd.read_csv(RAW / "annual.csv")
peers = pd.read_csv(RAW / "peers.csv")
src = pd.read_csv(RAW / "sources.csv")

FN = "맑은 고딕"
NAVY, GRID, HEAD, SUB, KEY = "17365D", "D9DEE5", "E8EDF3", "F5F7FA", "FFF7D6"
BLUE, GREEN, BLACK = "0000FF", "008000", "1A1A1A"
N0, N1, P1, P2, X1 = '#,##0;(#,##0);"-"', '#,##0.0;(#,##0.0);"-"', '0.0%;(0.0%);"-"', "0.00%", '0.0"x"'
thin = Side(style="thin", color=GRID)
wb = Workbook()
wb.remove(wb.active)
YC = ["H", "I", "J", "K", "L"]      # Forecast, DCF의 2027E~2031E 열
AC = ["D", "E", "F", "G", "H"]      # Assumptions 적용 열
CC = {"base": "IJKLM", "bear": "NOPQR", "bull": "STUVW"}


def sheet(name, title, sub, widths, tab=NAVY):
    ws = wb.create_sheet(name)
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = tab
    ws.column_dimensions["A"].width = 2
    for i, w in enumerate(widths, 2):
        ws.column_dimensions[L(i)].width = w
    ws["B1"] = title
    ws["B1"].font = Font(name=FN, size=15, bold=True, color=NAVY)
    ws["B2"] = sub
    ws["B2"].font = Font(name=FN, size=9, color="666666")
    ws.row_dimensions[1].height = 24
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    return ws


def put(ws, ref, v, fmt=None, kind=None, bold=False, fill=None, align=None, wrap=False, size=10, color=None):
    c = ws[ref]
    c.value = v
    if kind is None and isinstance(v, str) and v.startswith("="):
        kind = "link" if "!" in v else "calc"
    col = color or {"input": BLUE, "link": GREEN}.get(kind, BLACK)
    c.font = Font(name=FN, size=size, bold=bold, color=col)
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = PatternFill("solid", fgColor=fill)
    h = align or ("right" if fmt else "left")
    c.alignment = Alignment(horizontal=h, vertical="center", wrap_text=wrap, indent=1 if h == "left" and not ref.startswith("B") else 0)
    c.border = Border(bottom=thin)
    return c


def header(ws, row, labels, start=2):
    for i, x in enumerate(labels):
        c = ws.cell(row, start + i, x)
        c.font = Font(name=FN, size=10, bold=True, color=NAVY)
        c.fill = PatternFill("solid", fgColor=HEAD)
        c.alignment = Alignment(horizontal="left" if i == 0 else "center", vertical="center", wrap_text=True)
        c.border = Border(top=Side(style="medium", color=NAVY), bottom=Side(style="thin", color=NAVY))


def section(ws, row, text):
    c = ws.cell(row, 2, text)
    c.font = Font(name=FN, size=11, bold=True, color=NAVY)
    ws.row_dimensions[row].height = 22


def note(ws, ref, text):
    ws[ref] = text
    ws[ref].font = Font(name=FN, size=9, color="666666")
    ws[ref].alignment = Alignment(horizontal="left", vertical="center", indent=0 if ref.startswith("B") else 1)


cover = sheet("Cover", "비츠로셀 (082920 KQ) 재무모델", "작성 임민하 | 기준일 2026년 12월 22일 | 단위 억원, 별도 표기 제외", [30, 15, 15, 15, 15, 15, 48])
CASE = "Cover!$C$5"

# ---------------------------------------------------------------- Sources
ws = sheet("Sources", "출처 목록", "모든 입력값의 출처 번호. 다른 시트의 출처 열과 연결", [8, 28, 44, 12, 16, 60, 48], "7F7F7F")
header(ws, 4, ["번호", "제공자", "문서", "날짜", "성격", "주소", "사용 항목"])
for i, r in enumerate(src.itertuples(index=False), 5):
    for j, v in enumerate(r):
        put(ws, f"{L(2 + j)}{i}", "" if pd.isna(v) else v, wrap=j in (2, 6), size=9)
    ws[f"G{i}"].hyperlink = r.url
    ws[f"G{i}"].font = Font(name=FN, size=9, color="1F5FAE", underline="single")
    ws.row_dimensions[i].height = 26
ws.freeze_panes = "B5"

# ---------------------------------------------------------------- Hist_FS
hf = sheet("Hist_FS", "과거 재무제표", "연간은 S1·S2·D5, 2026년 3분기는 분기보고서 원문(D1). 원자료 백만원과 원을 억원으로 환산",
           [34, 12, 12, 12, 12, 12, 3, 12, 12, 12, 12, 14, 22], "4F6D8F")
section(hf, 4, "연간 요약 (억원)")
header(hf, 5, ["항목", "2021A", "2022A", "2023A", "2024A", "2025A"])
names = dict(revenue="매출", gross_profit="매출총이익", operating_income="영업이익", net_income="순이익", da="감가상각비", cfo="영업현금흐름",
             capex="CAPEX", dividends="배당금 지급", cash="현금및현금성자산", st_fin="단기금융상품", lt_fin="장기금융상품", receivables="매출채권",
             inventory="재고자산", total_assets="자산총계", debt="차입금(리스 포함)", equity="자본총계")
HF = {}
for i, r in enumerate(an.itertuples(index=False), 6):
    HF[r.item] = i
    put(hf, f"B{i}", names[r.item])
    for j, y in enumerate(["fy2021", "fy2022", "fy2023", "fy2024", "fy2025"]):
        put(hf, f"{L(3 + j)}{i}", f"={getattr(r, y)}/100", N0, "input")
i = 6 + len(an)
ratios = [("매출 증가율", lambda c, p: f"={c}{HF['revenue']}/{p}{HF['revenue']}-1" if p else None, P1),
          ("매출총이익률", lambda c, p: f"={c}{HF['gross_profit']}/{c}{HF['revenue']}", P1),
          ("영업이익률", lambda c, p: f"={c}{HF['operating_income']}/{c}{HF['revenue']}", P1),
          ("CAPEX / 매출", lambda c, p: f"={c}{HF['capex']}/{c}{HF['revenue']}", P1),
          ("잉여현금흐름", lambda c, p: f"={c}{HF['cfo']}-{c}{HF['capex']}", N0),
          ("순이익 대비 잉여현금흐름", lambda c, p: f"=({c}{HF['cfo']}-{c}{HF['capex']})/{c}{HF['net_income']}", P1)]
for k, (lab, fn, fmt) in enumerate(ratios):
    r = i + 1 + k
    put(hf, f"B{r}", lab, fill=SUB)
    for j in range(5):
        c, p = L(3 + j), L(2 + j) if j else None
        f = fn(c, p)
        put(hf, f"{c}{r}", f if f else "", fmt, fill=SUB)
R5 = i + len(ratios) + 2
put(hf, f"B{R5}", "2021~2025 CAPEX 합계 / 매출 합계", bold=True)
put(hf, f"C{R5}", f"=SUM(C{HF['capex']}:G{HF['capex']})/SUM(C{HF['revenue']}:G{HF['revenue']})", P2, bold=True)
note(hf, f"D{R5}", "유지보수 CAPEX 비율의 근거")

section(hf, R5 + 2, "2026년 3분기 손익 원문 (억원)")
r0 = R5 + 3
header(hf, r0, ["항목", "3Q26", "1~9월 26", "3Q25", "1~9월 25", "3Q YoY"])
IS = {}
for i, r in enumerate(isq.itertuples(index=False), r0 + 1):
    IS[r.key] = i
    put(hf, f"B{i}", r.item)
    for c, v in zip("CDEF", (r.q3_2026, r.m9_2026, r.q3_2025, r.m9_2025)):
        put(hf, f"{c}{i}", f"={int(v)}/10^8" if pd.notna(v) else "", N1, "input")
    if pd.notna(r.q3_2026) and pd.notna(r.q3_2025) and r.key in ("revenue", "gross_profit", "sga", "operating_income", "pretax", "net_income"):
        put(hf, f"G{i}", f"=C{i}/E{i}-1", P1)
    put(hf, f"I{i}", f"{r.location} ({r.source})", size=9)

hf["I4"] = "2026년 9월 말 재무상태와 주석 원문"
hf["I4"].font = Font(name=FN, size=11, bold=True, color=NAVY)
header(hf, 5, ["항목", "", "2026.09", "2025.12", "단위", "위치 (출처)"], 9)
BS = {}
units = {"shares_issued": ("주", 1), "treasury": ("주", 1), "itron_usd": ("USD", 1)}
for i, r in enumerate(bs.itertuples(index=False), 6):
    BS[r.key] = i
    u, _ = units.get(r.key, ("억원", 0))
    put(hf, f"I{i}", r.item, size=9)
    hf[f"J{i}"].border = Border(bottom=thin)
    for c, v in zip("KL", (r.sep_2026, r.dec_2025)):
        put(hf, f"{c}{i}", (f"={int(v)}/10^8" if u == "억원" else int(v)) if pd.notna(v) else "", N1 if u == "억원" else N0, "input")
    put(hf, f"M{i}", u, size=9, align="center")
    put(hf, f"N{i}", f"{r.location} ({r.source})", size=9)
last_bs = 6 + len(bs)

def HIS(key, col):
    return f"Hist_FS!${col}${IS[key]}"


def HBS(key, col="K"):
    return f"Hist_FS!${col}${BS[key]}"


# ---------------------------------------------------------------- Quarterly
q = sheet("Quarterly", "분기 실적과 3분기 영업외손익 분해", "분기 손익은 S1, 3Q26과 3Q25는 분기보고서 원문(D1)과 대조",
          [46, 11, 11, 11, 11, 13, 11, 11, 11, 11, 11, 11, 16], "4F6D8F")
qs = list(qt.quarter)
header(q, 4, ["억원"] + qs)
rows = [("매출", "revenue"), ("매출원가", "cogs"), ("영업이익", "operating_income"), ("순이익", "net_income")]
QR = {}
for i, (lab, k) in enumerate(rows, 5):
    QR[k] = i
    put(q, f"B{i}", lab)
    for j, v in enumerate(qt[k]):
        put(q, f"{L(3 + j)}{i}", f"={v}/100", N0, "input")
extra = [("매출총이익률", "=1-{c}6/{c}5"), ("영업이익률", "={c}7/{c}5"), ("매출 YoY", "={c}5/{p}5-1"), ("영업이익 YoY", "={c}7/{p}7-1")]
for i, (lab, f) in enumerate(extra, 9):
    put(q, f"B{i}", lab, fill=SUB)
    for j in range(len(qs)):
        ok = "{p}" not in f or j >= 4
        put(q, f"{L(3 + j)}{i}", f.format(c=L(3 + j), p=L(j - 1) if j >= 4 else "") if ok else "", P1, fill=SUB)
put(q, "B13", "평균 원·달러 환율 (원)")
for j, v in enumerate(qt.fx_avg):
    put(q, f"{L(3 + j)}13", v if pd.notna(v) else "", N1, "input")
QC = {k: L(3 + j) for j, k in enumerate(qs)}
put(q, "B14", "2026년 1~9월 평균 환율", bold=True)
put(q, "C14", f"=AVERAGE({QC['1Q26']}13:{QC['3Q26']}13)", N1, bold=True)
put(q, "B15", "2025년 1~9월 평균 환율")
put(q, "C15", f"=AVERAGE({QC['1Q25']}13:{QC['3Q25']}13)", N1)
put(q, "B16", "2026년 1~9월 환율 상승률")
put(q, "C16", "=C14/C15-1", P1)

section(q, 18, "3Q26 영업외손익 분해 (억원)")
header(q, 19, ["구성", "3Q26", "3Q25", "차이", "3Q26 비중", "출처"])
dec = [("금융자산 평가손익", "={a}-{b}", ("fvtpl_val_gain", "fvtpl_val_loss")), ("금융자산 관련 실현손익", "={a}-{b}", ("fvtpl_gain", "fvtpl_loss")),
       ("이자손익", "={a}-{b}", ("interest_income", "interest_expense")),
       ("외환차손익과 외화환산손익", "={a}+{b}-{c}-{d}", ("fx_gain", "fx_trans_gain", "fx_loss", "fx_trans_loss")),
       ("화재손실", "=-{a}", ("fire_loss",)), ("기타 (잡손익, 기부금)", "={a}-{b}", ("misc", "donation"))]
for i, (lab, f, ks) in enumerate(dec, 20):
    put(q, f"B{i}", lab)
    for col, h in (("C", "C"), ("D", "E")):
        put(q, f"{col}{i}", f.format(**dict(zip("abcd", (HIS(k, h) for k in ks)))), N1)
    put(q, f"E{i}", f"=C{i}-D{i}", N1)
    put(q, f"F{i}", f"=C{i}/C$26", P1)
    put(q, f"G{i}", "주석 30 (D1)" if i < 23 else "주석 31 (D1)", size=9)
put(q, "B26", "영업외손익 합계", bold=True, fill=SUB)
for c in "CDE":
    put(q, f"{c}26", f"=SUM({c}20:{c}25)", N1, bold=True, fill=SUB)
put(q, "F26", "=SUM(F20:F25)", P1, fill=SUB)
put(q, "B27", "손익계산서 영업외손익")
put(q, "C27", "=" + HIS("nonop", "C"), N1)
put(q, "D27", "=" + HIS("nonop", "E"), N1)
put(q, "B28", "차이 (0이어야 함)")
put(q, "C28", "=ROUND(C26-C27,1)", N1)
put(q, "D28", "=ROUND(D26-D27,1)", N1)
note(q, "B29", "2026년 12월 16일 보고서는 영업외손익 악화분 188억원을 화재손실로 추정했으나, 주석 31의 화재손실은 23.5억원")
put(q, "B30", "화재손실이 영업외손실에서 차지하는 비중", bold=True)
put(q, "C30", "=C24/C26", P1, bold=True)
put(q, "B31", "일회성 제외 3Q26 순이익 (평가·외환·화재 제외)")
put(q, "C31", f"={HIS('net_income', 'C')}-(C20+C23+C24)*(1-{HIS('tax', 'C')}/{HIS('pretax', 'C')})", N0)
q.freeze_panes = "C5"

# ---------------------------------------------------------------- Segments
sg = sheet("Segments", "제품별 매출과 성장률 분해", "분기보고서 '매출 및 수주상황' 원문(D1, D2). 2025년 1~9월은 묶음 공시라 방산·기타를 한 그룹으로 비교",
           [32, 12, 12, 12, 12, 12, 12, 12, 12, 36], "4F6D8F")
header(sg, 4, ["제품 (억원)", "2024A", "2025A", "1~9월 25", "1~9월 26", "1~9월 26 수출", "그룹"])
gname = dict(bobbin="스마트미터 (Bobbin)", high_temp="고온전지", wound="Wound (국내 군용)", defense_other="방산(앰플·열전지)·기타", service="운송·용역")
prods = ps[~ps.group.isin(["subtotal_9m25"])]
r = 5
SG = {}
for t in prods.itertuples(index=False):
    put(sg, f"B{r}", t.product)
    for c, v in zip("CDEFG", (t.fy2024, t.fy2025, t.m9_2025, t.m9_2026, t.m9_2026_export)):
        put(sg, f"{c}{r}", f"={int(v)}/100" if pd.notna(v) else "", N1, "input")
    put(sg, f"H{r}", t.group, size=9, align="center")
    SG.setdefault(t.group, []).append(r)
    SG[t.product] = r
    r += 1
put(sg, f"B{r}", "연결 매출 합계", bold=True, fill=SUB)
for c in "CDEFG":
    put(sg, f"{c}{r}", f"=SUM({c}5:{c}{r - 1})" if c != "E" else f"=SUM(E5:E{r - 1})+E{r + 1}", N1, bold=True, fill=SUB)
TOT = r
put(sg, f"B{r + 1}", "방산·기타 제품 2025년 1~9월 (묶음 공시)")
put(sg, f"E{r + 1}", f"={int(ps[ps.group == 'subtotal_9m25'].m9_2025.iloc[0])}/100", N1, "input")
D925 = r + 1
r += 3
section(sg, r, "그룹별 성장률")
header(sg, r + 1, ["그룹 (억원)", "2024A", "2025A", "1~9월 25", "1~9월 26", "2025 성장률", "1~9월 성장률", "4Q25", "수출 비중", "해석"])
expl = dict(bobbin="환율 상승 효과를 빼면 약 1% 성장. 성숙 사업", high_temp="성장의 중심. 북미 경쟁사 화재 반사 수요 포함",
            wound="국내 군 납품. 연말 집중", defense_other="열전지와 앰플 수출이 증가를 주도", service="수출 물량 연동")
G = {}
G0 = r + 2
last = SG["service"][-1]
for i, (g, nm) in enumerate(gname.items(), G0):
    G[g] = i
    put(sg, f"B{i}", nm)
    for c in "CDEF":
        f = f"=SUMIF($H$5:$H${last},\"{g}\",{c}$5:{c}${last})"
        put(sg, f"{c}{i}", f"=E{D925}" if (c == "E" and g == "defense_other") else f, N1)
    put(sg, f"G{i}", f"=D{i}/C{i}-1", P1)
    put(sg, f"H{i}", f"=F{i}/E{i}-1", P1)
    put(sg, f"I{i}", f"=D{i}-E{i}", N1)
    put(sg, f"J{i}", f"=SUMIF($H$5:$H${last},\"{g}\",$G$5:$G${last})/F{i}", P1)
    put(sg, f"K{i}", expl[g], size=9)
GT = G0 + 5
put(sg, f"B{GT}", "별도 매출 합계", bold=True, fill=SUB)
for c in "CDEFI":
    put(sg, f"{c}{GT}", f"=SUM({c}{G0}:{c}{GT - 1})", N1, bold=True, fill=SUB)
put(sg, f"G{GT}", f"=D{GT}/C{GT}-1", P1, fill=SUB)
put(sg, f"H{GT}", f"=F{GT}/E{GT}-1", P1, bold=True, fill=SUB)
put(sg, f"J{GT}", f"=SUM(G5:G{last})/F{GT}", P1, bold=True, fill=SUB)
r = GT + 2
section(sg, r, "기존 사업 성장률의 범위 (2026년 1~9월)")
O = r + 1
ri = SG["캐나다 Innova"]
lines = [("연결 매출 증가율", f"=F{TOT}/E{TOT}-1", P1, "공시 기준"),
         ("하한: Innova 매출 전액 제외", f"=(F{TOT}-F{ri})/E{TOT}-1", P1, "Innova에 판매한 자사 전지까지 제외돼 과소 계산"),
         ("상한: 별도 매출 증가율", f"=H{GT}", P1, "Innova 앞 판매를 포함. 인수 전에도 외부 고객이었다면 실제에 가까움"),
         ("환율 효과 (수출 비중 × 환율 상승률)", f"=J{GT}*Quarterly!C16", P1, "2025년 1~9월 대비 평균 환율 상승"),
         ("고정환율 하한", f"=(1+C{O + 1})/(1+C{O + 3})-1", P1, ""),
         ("고정환율 상한", f"=(1+C{O + 2})/(1+C{O + 3})-1", P1, ""),
         ("고정환율 스마트미터 성장률", f"=(1+H{G['bobbin']})/(1+J{G['bobbin']}*Quarterly!C16)-1", P1, "환율 효과를 제외한 스마트미터 성장"),
         ("연결 조정 / Innova 매출", f"=(F{TOT}-F{GT}-F{ri})/F{ri}", P1, "Innova가 구매한 자사 전지 매출의 제거분. 추정에 사용")]
for i, (lab, f, fm, ex) in enumerate(lines, O):
    put(sg, f"B{i}", lab, bold=i in (O + 1, O + 2))
    put(sg, f"C{i}", f, fm, bold=i in (O + 1, O + 2))
    note(sg, f"D{i}", ex)
ELIM = f"Segments!$C${O + 7}"
sg.freeze_panes = "C5"

# ---------------------------------------------------------------- Assumptions
asu = sheet("Assumptions", "가정", "파란 글씨를 바꾸면 전체 모델이 다시 계산됨. 적용 열은 Cover의 시나리오 선택을 따름",
            [40, 8] + [9] * 5 + [8.5] * 15 + [90], "C8702A")
asu["D3"], asu["I3"], asu["N3"], asu["S3"] = "적용", "기본", "약세", "강세"
for c in ("D3", "I3", "N3", "S3"):
    asu[c].font = Font(name=FN, size=10, bold=True, color=NAVY)
header(asu, 4, ["연도별 가정", "단위"] + A["years"] * 4 + ["근거"])
AR = {}
fm = {"%": P1, "%p": P1, "억원": N0, "원": N0, "배": "0.0", "년": "0", "": "0.00"}
r = 5


def triple(r, v, fmt, n):
    for cs, cols in CC.items():
        for j in range(n):
            put(asu, f"{cols[j]}{r}", v[cs][j] if n > 1 else v[cs], fmt, "input", fill=KEY if cs == "base" else None)
    for j in range(n):
        put(asu, f"{AC[j]}{r}", f"=CHOOSE({CASE},{CC['base'][j]}{r},{CC['bear'][j]}{r},{CC['bull'][j]}{r})", fmt, "calc", bold=True, fill=SUB)


for k, v in A["yearly"].items():
    AR[k] = r
    put(asu, f"B{r}", v["label"])
    put(asu, f"C{r}", v["unit"], align="center", size=9)
    triple(r, v, fm[v["unit"]], 5)
    put(asu, f"X{r}", v["why"], size=9)
    r += 1
r += 1
section(asu, r, "시나리오별 단일 가정")
r += 1
for k, v in A["case_scalar"].items():
    AR[k] = r
    put(asu, f"B{r}", v["label"])
    put(asu, f"C{r}", v["unit"], align="center", size=9)
    triple(r, v, fm[v["unit"]], 1)
    put(asu, f"X{r}", v["why"], size=9)
    r += 1
r += 1
section(asu, r, "공통 가정")
r += 1
CM = {}
for k, v in A["common"].items():
    CM[k] = f"Assumptions!$D${r}"
    put(asu, f"B{r}", v["label"])
    put(asu, f"C{r}", v["unit"], align="center", size=9)
    f = P2 if k in ("rf", "mrp") else ("#,##0.0" if k == "fx_spot" else fm[v["unit"]])
    put(asu, f"D{r}", v["value"], f, "input", fill=KEY)
    put(asu, f"E{r}", v["why"], size=9)
    r += 1
asu.freeze_panes = "D5"


def AY(k, j):
    return f"Assumptions!{AC[j]}${AR[k]}"


# ---------------------------------------------------------------- Forecast
fc = sheet("Forecast", "실적 추정", "2026년 1~9월 실적 → 4Q26 추정 → 2027~2031년. 성장률은 고정환율 기준이며 환율 효과는 2027년에 한 번 반영",
           [36, 11, 11, 11, 11, 11, 11, 11, 11, 11, 11, 60], "2E7D6B")
section(fc, 4, "1. 기존 사업 기준 이익률과 환율 환산")
pre = [("2026년 1~9월 연결 영업이익", "=" + HIS("operating_income", "D"), N1, "D1"),
       ("(-) Innova 영업이익 추정", f"={HBS('innova_ni_9m26')}/({HBS('innova_ni_2025', 'L')}/{HBS('innova_op_2025', 'L')})", N1, "1~9월 순이익을 2025년 순이익/영업이익 비율로 환산"),
       ("(+) 인수 무형자산 상각 증가분", f"={HIS('amortization', 'D')}-{HIS('amortization', 'F')}", N1, "연결에서 추가된 상각비"),
       ("(+) 임원 퇴직금", "=" + CM["severance"], N1, "2분기 일회성"),
       ("기존 사업 조정 영업이익", "=C5-C6+C7+C8", N1, ""),
       ("기존 사업 매출", f"={HIS('revenue', 'D')}-{HIS('innova_revenue', 'D')}", N1, "연결 매출 - Innova 매출"),
       ("기준 영업이익률 (1~9월 평균 환율)", "=C9/C10", P1, "환율 1,463원에서의 이익률"),
       ("환율 변화율 (2027년 이후 가정)", f"=Assumptions!D{AR['fx']}/Quarterly!C14-1", P1, ""),
       ("환산 영업이익률 (2027년 이후)", f"=1-(1-C11)*(1+{CM['hedge']}*C12)/(1+Segments!J{GT}*C12)", P1, "매출은 수출 비중만큼, 원가는 연동 비율만큼 변동"),
       ("환산 영업이익률 (4Q26)", f"=1-(1-C11)*(1+{CM['hedge']}*({CM['fx_4q26']}/Quarterly!C14-1))/(1+Segments!J{GT}*({CM['fx_4q26']}/Quarterly!C14-1))", P1, "")]
for i, (lab, f, fmt, ex) in enumerate(pre, 5):
    b = i in (11, 13)
    put(fc, f"B{i}", lab, bold=b)
    put(fc, f"C{i}", f, fmt, bold=b)
    note(fc, f"D{i}", ex)
section(fc, 16, "2. 매출 (억원)")
FY = ["2024A", "2025A", "1~9월 26A", "4Q26E", "2026E"] + A["years"]
header(fc, 17, ["항목"] + FY + ["추정 방식"])
F = {}
r = 18
q4k = dict(bobbin="q4_bobbin", high_temp="q4_hightemp", wound="q4_wound", defense_other="q4_defense", service="q4_service")
gk = dict(bobbin="g_bobbin", high_temp="g_hightemp", wound="g_wound", defense_other="g_defense", service="g_service")
for g, nm in gname.items():
    F[g] = r
    put(fc, f"B{r}", nm)
    put(fc, f"C{r}", f"=Segments!C{G[g]}", N0)
    put(fc, f"D{r}", f"=Segments!D{G[g]}", N0)
    put(fc, f"E{r}", f"=Segments!F{G[g]}", N0)
    put(fc, f"F{r}", f"=Segments!I{G[g]}*(1+{CM[q4k[g]]})*(1+Segments!J{G[g]}*({CM['fx_4q26']}/Quarterly!{QC['4Q25']}13-1))", N0)
    put(fc, f"G{r}", f"=E{r}+F{r}", N0)
    put(fc, f"H{r}", f"=G{r}*(1+Segments!$J{G[g]}*$G$45)*(1+{AY(gk[g], 0)})", N0)
    for j in range(1, 5):
        put(fc, f"{YC[j]}{r}", f"={YC[j - 1]}{r}*(1+{AY(gk[g], j)})", N0)
    put(fc, f"M{r}", "4Q25 × (1+성장률) × 환율 효과, 이후 고정환율 성장률", size=9)
    r += 1
F["elim"] = r
put(fc, f"B{r}", "연결 조정 (Innova 앞 판매 제거)")
put(fc, f"C{r}", f"=Segments!C{TOT}-Segments!C{GT}", N0)
put(fc, f"D{r}", f"=Segments!D{TOT}-Segments!D{GT}-Segments!D{ri}", N0)
put(fc, f"E{r}", f"=Segments!F{TOT}-Segments!F{GT}-Segments!F{ri}", N0)
put(fc, f"F{r}", f"={ELIM}*F{r + 2}", N0)
put(fc, f"G{r}", f"=E{r}+F{r}", N0)
for c in YC:
    put(fc, f"{c}{r}", f"={ELIM}*{c}{r + 2}", N0)
put(fc, f"M{r}", "Innova 매출 대비 1~9월 비율 유지", size=9)
r += 1
F["core"] = r
put(fc, f"B{r}", "기존 사업", bold=True, fill=SUB)
for c in "CDEFG" + "".join(YC):
    put(fc, f"{c}{r}", f"=SUM({c}18:{c}{r - 1})", N0, bold=True, fill=SUB)
r += 1
F["innova"] = r
put(fc, f"B{r}", "Innova", bold=True)
put(fc, f"C{r}", 0, N0, "input")
put(fc, f"D{r}", f"=Segments!D{ri}", N0)
put(fc, f"E{r}", f"=Segments!F{ri}", N0)
put(fc, f"F{r}", "=" + CM["q4_innova"], N0)
put(fc, f"G{r}", f"=E{r}+F{r}", N0)
put(fc, f"H{r}", f"=G{r}*(1+$G$45)*(1+{AY('g_innova', 0)})", N0)
for j in range(1, 5):
    put(fc, f"{YC[j]}{r}", f"={YC[j - 1]}{r}*(1+{AY('g_innova', j)})", N0)
put(fc, f"M{r}", "2025년은 4분기만 연결 반영. 2025년 연간은 299억원", size=9)
r += 1
F["new"] = r
put(fc, f"B{r}", "신사업 (드론용 전지, 커패시터)", bold=True)
for c in "CDEFG":
    put(fc, f"{c}{r}", 0, N0, "input")
for j, c in enumerate(YC):
    put(fc, f"{c}{r}", "=" + AY("new_rev", j), N0)
put(fc, f"M{r}", "확정 공급계약 미확인. 공시 목표의 1년 지연 달성", size=9)
r += 1
F["rev"] = r
put(fc, f"B{r}", "연결 매출", bold=True, fill=HEAD)
for c in "CDEFG" + "".join(YC):
    put(fc, f"{c}{r}", f"={c}{F['core']}+{c}{F['innova']}+{c}{F['new']}", N0, bold=True, fill=HEAD)
r += 1
F["yoy"] = r
put(fc, f"B{r}", "증가율")
put(fc, f"D{r}", f"=D{r - 1}/C{r - 1}-1", P1)
put(fc, f"G{r}", f"=G{r - 1}/D{r - 1}-1", P1)
for c, p in zip(YC, ["G"] + YC):
    put(fc, f"{c}{r}", f"={c}{r - 1}/{p}{r - 1}-1", P1)
assert r == 28, r

section(fc, 30, "3. 손익 (억원)")
header(fc, 31, ["항목"] + FY + ["추정 방식"])
P = dict(m=32, core=33, inn=34, new=35, op=36, opm=37, fin=38, pbt=39, ni=40, eps=41, dps=42)
put(fc, "B32", "기존 사업 영업이익률")
put(fc, "F32", "=C14", P1)
for j, c in enumerate(YC):
    put(fc, f"{c}32", f"=$C$13+{AY('m_drift', j)}", P1)
put(fc, "M32", "환산 이익률 + 시나리오 조정", size=9)
put(fc, "B33", "기존 사업 영업이익")
put(fc, "F33", f"=F{F['core']}*F32", N0)
put(fc, "B34", "Innova 영업이익 (인수 상각 차감 후)")
put(fc, "F34", f"=F{F['innova']}*{AY('m_innova', 0)}-C7/3", N0)
put(fc, "B35", "신사업 영업이익 (증설 상각비 포함)")
put(fc, "F35", 0, N0, "input")
for j, c in enumerate(YC):
    put(fc, f"{c}33", f"={c}{F['core']}*{c}32", N0)
    put(fc, f"{c}34", f"={c}{F['innova']}*{AY('m_innova', j)}-{AY('ppa', j)}", N0)
    put(fc, f"{c}35", f"={c}{F['new']}*{AY('new_margin', j)}+{AY('new_start', j)}-DCF!{c}9", N0)
put(fc, "B36", "영업이익", bold=True, fill=HEAD)
put(fc, "C36", f"=Hist_FS!F{HF['operating_income']}", N0, bold=True, fill=HEAD)
put(fc, "D36", f"=Hist_FS!G{HF['operating_income']}", N0, bold=True, fill=HEAD)
put(fc, "E36", "=" + HIS("operating_income", "D"), N0, bold=True, fill=HEAD)
put(fc, "F36", "=F33+F34+F35", N0, bold=True, fill=HEAD)
put(fc, "G36", "=E36+F36", N0, bold=True, fill=HEAD)
for c in YC:
    put(fc, f"{c}36", f"={c}33+{c}34+{c}35", N0, bold=True, fill=HEAD)
put(fc, "B37", "영업이익률")
for c in "CDEFG" + "".join(YC):
    put(fc, f"{c}37", f"={c}36/{c}{F['rev']}", P1)
put(fc, "B38", "금융손익")
put(fc, "F38", f"=DCF!$D$34*{CM['fin_yield']}/4", N0)
for c in YC:
    put(fc, f"{c}38", f"=DCF!$D$34*{CM['fin_yield']}", N0)
put(fc, "M38", "금융자산 × 수익률. 평가손익과 외환손익은 추정하지 않음", size=9)
put(fc, "B39", "세전이익")
put(fc, "E39", "=" + HIS("pretax", "D"), N0)
put(fc, "B40", "순이익", bold=True, fill=HEAD)
put(fc, "C40", f"=Hist_FS!F{HF['net_income']}", N0, bold=True, fill=HEAD)
put(fc, "D40", f"=Hist_FS!G{HF['net_income']}", N0, bold=True, fill=HEAD)
put(fc, "E40", "=" + HIS("net_income", "D"), N0, bold=True, fill=HEAD)
for c in ["F"] + YC:
    put(fc, f"{c}39", f"={c}36+{c}38", N0)
    put(fc, f"{c}40", f"={c}39*(1-{CM['tax']})", N0, bold=True, fill=HEAD)
put(fc, "G39", "=E39+F39", N0)
put(fc, "G40", "=E40+F40", N0, bold=True, fill=HEAD)
put(fc, "B41", "EPS (원, 유통주식 수 기준)", bold=True)
put(fc, "B42", "주당배당금 (원)")
for c in ["C", "D", "G"] + YC:
    put(fc, f"{c}41", f"={c}40*10^8/DCF!$D$41", N0, bold=True)
for c in ["G"] + YC:
    put(fc, f"{c}42", f"={c}41*{CM['payout']}", N0)
put(fc, "M42", "연결 순이익의 25% (D3). 2025년 실제 배당은 260원", size=9)
section(fc, 44, "4. 환율 보조 계산")
put(fc, "B45", "2026년 평균 대비 2027년 환율 변화율")
put(fc, "F45", f"=(Quarterly!C14*3+{CM['fx_4q26']})/4", N1)
put(fc, "G45", f"=Assumptions!D{AR['fx']}/F45-1", P1)
note(fc, "H45", "F열은 2026년 평균 환율 추정")
fc.freeze_panes = "C5"

# ---------------------------------------------------------------- WACC
w = sheet("WACC", "할인율", "화재 위험은 할인율에 더하지 않고 현금흐름에서 차감 (DCF 시트). 이전 보고서의 고유위험 1.0%p 제거",
          [38, 14, 14, 14, 14, 60], "2E7D6B")
header(w, 4, ["항목", "값", "근거"])
wl = [("무위험수익률", "=" + CM["rf"], P2, "국고채 10년, 2026년 12월 22일 (M5)"), ("관측 베타 (5년)", "=" + CM["beta_raw"], "0.00", "S3"),
      ("조정 베타 (Blume)", "=C6*2/3+1/3", "0.00", "관측 베타 2/3, 시장 베타 1/3"), ("시장위험프리미엄", "=" + CM["mrp"], P2, "한국공인회계사회 2026년 설문 (M6)"),
      ("자기자본비용", "=C5+C7*C8", P2, "CAPM"), ("차입금 비중", 0, P1, "차입금 없음. 리스부채 14억원은 순현금에서 차감"),
      ("WACC", "=ROUND(C9*(1-C10),3)", P1, "소수점 첫째 자리 반올림. DCF 시트가 이 셀만 참조")]
for i, (lab, f, fmt, ex) in enumerate(wl, 5):
    put(w, f"B{i}", lab, bold=i == 11, fill=HEAD if i == 11 else None)
    put(w, f"C{i}", f, fmt, "input" if f == 0 else None, bold=i == 11, fill=HEAD if i == 11 else None)
    put(w, f"D{i}", ex, size=9)
section(w, 13, "비교기업 베타 교차검증")
header(w, 14, ["기업", "관측 베타", "차입금/자본", "세율", "무차입 베타"])
for i, t in enumerate(peers.itertuples(index=False), 15):
    put(w, f"B{i}", t.company)
    put(w, f"C{i}", f"=Peers!P{5 + i - 15}", "0.00")
    put(w, f"D{i}", f"=Peers!Q{5 + i - 15}", "0.00")
    put(w, f"E{i}", 0.25, P1, "input")
    put(w, f"F{i}", f"=C{i}/(1+(1-E{i})*D{i})", "0.00")
put(w, "B19", "평균", bold=True, fill=SUB)
put(w, "F19", "=AVERAGE(F15:F18)", "0.00", bold=True, fill=SUB)
note(w, "B20", "장부 자본 기준 차입금 비율. 비교기업 무차입 베타 평균과 관측 베타 0.60이 비슷해 조정 베타 0.73은 보수적인 편")
section(w, 22, "이전 방식과 비교")
header(w, 23, ["항목", "2026.12.16 보고서", "이번 모델", "", "", "설명"])
cmp = [("고유위험 가산", 0.01, 0, P1, "같은 화재 위험을 할인율과 손실 추정에 두 번 반영한 문제를 수정"), ("WACC", 0.105, "=C11", P1, ""),
       ("화재 위험의 주당 가치 영향 (원)", -2890, "=DCF!D58", N0, "이전: WACC 9.5%일 때 26,000원과 10.5%일 때 23,110원의 차이")]
for i, (lab, a, b, fmt, ex) in enumerate(cmp, 24):
    put(w, f"B{i}", lab)
    put(w, f"C{i}", a, fmt, "input")
    put(w, f"D{i}", b, fmt, "input" if b == 0 else None)
    put(w, f"G{i}", ex, size=9)

# ---------------------------------------------------------------- DCF
d = sheet("DCF", "현금흐름할인 (DCF)", "평가기준일 2026년 12월 22일. 4Q26 현금흐름은 할인하지 않고, 2027년부터 연중 할인. 순금융자산은 2026년 9월 말",
          [40, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 58], "2E7D6B")
hy = ["2022A", "2023A", "2024A", "2025A", "4Q26E"] + A["years"]
hc = dict(zip("CDEF", "DEFG"))
section(d, 4, "1. CAPEX와 감가상각비 (억원)")
header(d, 5, ["항목"] + hy + ["산정 기준"])
RV = f"Forecast!{{c}}{F['rev']}"
put(d, "B6", "유지보수 CAPEX (과거는 전체 CAPEX)")
put(d, "B7", "증설 CAPEX (드론용 전지, 커패시터)")
put(d, "B8", "기존 자산 감가상각비")
put(d, "B9", "증설 설비 감가상각비")
put(d, "B10", "Innova 인수 무형자산 상각")
for c, h in hc.items():
    put(d, f"{c}6", f"=Hist_FS!{h}{HF['capex']}", N0)
    put(d, f"{c}8", f"=Hist_FS!{h}{HF['da']}", N0)
put(d, "G6", f"={CM['maint']}*Forecast!F{F['rev']}", N0)
put(d, "G7", "=" + CM["exp_4q26"], N0)
put(d, "G8", f"=({HIS('depreciation', 'D')}+{HIS('amortization', 'D')})/3", N0)
for j, c in enumerate(YC):
    p = "G" if j == 0 else YC[j - 1]
    put(d, f"{c}6", f"={CM['maint']}*(Forecast!{c}{F['core']}+Forecast!{c}{F['innova']})", N0)
    put(d, f"{c}7", "=" + AY("exp_capex", j), N0)
    put(d, f"{c}8", f"=G8*4+({CM['maint']}*Forecast!G{F['rev']}-G8*4)/{CM['da_speed']}" if j == 0 else f"={p}8+({p}6-{p}8)/{CM['da_speed']}", N0, "calc")
    put(d, f"{c}9", f"=SUM($G7:{p}7)/{CM['life']}+{c}7/{CM['life']}/2", N0, "calc")
    put(d, f"{c}10", "=" + AY("ppa", j), N0)
for r_, t_ in ((6, "매출의 4.5%. 2021~2025년 CAPEX 합계 / 매출 합계 (Hist_FS)"), (7, "회사 계획 1,220억원 (N1). 4Q26E~2031E 합계와 일치"),
               (8, "유지보수 CAPEX 수준으로 8년에 걸쳐 수렴"), (9, "10년 정액, 취득 연도 반기 상각. 신사업 영업이익에서 차감"), (10, "세후 현금 유출이 없으므로 FCFF에서 다시 더함")):
    put(d, f"M{r_}", t_, size=9)
section(d, 12, "2. 잉여현금흐름 (FCFF, 억원)")
header(d, 13, ["항목"] + hy + ["산정 기준"])
labs = {14: "영업이익", 15: "(-) 영업이익에 대한 세금", 16: "(+) 감가상각비", 17: "(-) 유지보수 CAPEX", 18: "(-) 증설 CAPEX", 19: "(-) 운전자본 증가",
        20: "(-) 화재 기대손실 (세후)", 21: "잉여현금흐름 (FCFF)", 22: "참고: 영업현금흐름 - CAPEX", 23: "할인 기간 (년)", 24: "할인계수", 25: "현재가치"}
for r_, t_ in labs.items():
    put(d, f"B{r_}", t_, bold=r_ in (21, 25), fill=HEAD if r_ in (21, 25) else None)
for c, h in hc.items():
    put(d, f"{c}14", f"=Hist_FS!{h}{HF['operating_income']}", N0)
    put(d, f"{c}22", f"=Hist_FS!{h}{HF['cfo']}-Hist_FS!{h}{HF['capex']}", N0)
MINOR = f"{CM['fire_minor_p']}*{HIS('fire_loss', 'C')}"
for j, c in enumerate(["G"] + YC):
    fcol = "F" if c == "G" else c
    prev = "G" if j <= 1 else YC[j - 2]
    put(d, f"{c}14", f"=Forecast!{fcol}36", N0)
    put(d, f"{c}15", f"=-{c}14*{CM['tax']}", N0, "calc")
    put(d, f"{c}16", f"=SUM({c}8:{c}10)", N0)
    put(d, f"{c}17", f"=-{c}6", N0)
    put(d, f"{c}18", f"=-{c}7", N0)
    if c == "G":
        put(d, "G19", 0, N0, "input")
        put(d, "G20", 0, N0, "input")
    else:
        put(d, f"{c}19", f"=-{CM['nwc']}*(Forecast!{c}{F['rev']}-Forecast!{prev}{F['rev']})", N0)
        put(d, f"{c}20", f"=-(Assumptions!$D${AR['p_fire']}*{CM['fire_major_loss']}*Forecast!{c}33+{MINOR})*(1-{CM['tax']})", N0)
    put(d, f"{c}21", f"=SUM({c}14:{c}20)", N0, bold=True, fill=HEAD)
    put(d, f"{c}23", 0 if c == "G" else 0.5 + (j - 1), "0.0", "input")
    put(d, f"{c}24", f"=1/(1+WACC!$C$11)^{c}23", "0.000", "calc")
    put(d, f"{c}25", f"={c}21*{c}24", N0, bold=True, fill=HEAD)
for r_, t_ in ((15, "2026년 1~9월 유효세율 23%"), (19, "매출 증가분의 35%. 4Q26은 0으로 가정"), (20, "대형 화재 확률 × 기존 사업 1년 영업이익 + 소형 화재 확률 × 23.5억원"),
               (22, "과거 공시 현금흐름 비교용. FCFF와 정의가 다름"), (24, "연중 현금 유입 가정")):
    put(d, f"M{r_}", t_, size=9)

section(d, 27, "3. 영업가치에서 주주가치까지")
header(d, 28, ["항목", "부호", "억원", "주당 (원)", "근거"])
br = [(29, "2027~2031년 FCFF 현재가치", "+", "=SUM(H25:L25)", ""), (30, "영구가치 현재가치", "+", "=D53", "아래 4번"),
      (31, "4Q26 FCFF", "+", "=G25", "9월 말 순금융자산 이후 12월 말까지의 현금흐름"), (32, "영업가치", "=", "=SUM(D29:D31)", ""),
      (34, "금융자산", "+", f"={HBS('cash')}+{HBS('st_fin')}+{HBS('lt_fin')}", "현금 183억원, 단기금융상품 1,297억원, 장기금융상품 260억원 (D1). 이전 보고서는 장기금융상품을 제외"),
      (35, "리스부채", "-", f"=-({HBS('lease_st')}+{HBS('lease_lt')})", "유동 4억원, 비유동 10억원. 차입금은 0원 (D1)"),
      (36, "순확정급여부채 (세후)", "-", f"=-{HBS('pension')}*(1-{CM['tax']})", "9월 말 52억원 (D1)"),
      (37, "Itron 소송 기대손실 (세후)", "-", f"=-{HBS('itron_usd')}*{CM['fx_spot']}/10^8*{CM['lit_p']}*(1-{CM['tax']})", "청구액 793만 달러 × 손실 확률 50%"),
      (38, "순금융자산", "=", "=SUM(D34:D37)", ""), (39, "주주가치", "=", "=D32+D38", "비지배지분 없음")]
for r_, lab, sg_, f, ex in br:
    b = sg_ == "="
    put(d, f"B{r_}", lab, bold=b, fill=SUB if b else None)
    put(d, f"C{r_}", "'" + sg_ if False else {"=": "합계", "+": "더함", "-": "뺌"}[sg_], size=9, align="center", fill=SUB if b else None)
    put(d, f"D{r_}", f, N0, bold=b, fill=SUB if b else None)
    put(d, f"E{r_}", f"=D{r_}*10^8/$D$41", N0, bold=b, fill=SUB if b else None)
    note(d, f"F{r_}", ex)
put(d, "B40", "자기주식 (주)")
put(d, "D40", "=" + HBS("treasury"), N0)
put(d, "B41", "유통주식 수 (주)")
put(d, "D41", f"={HBS('shares_issued')}-D40", N0)
note(d, "F41", "발행주식 45,139,477주 - 자기주식")
put(d, "B42", "주당 가치 (원)", bold=True, fill=KEY)
put(d, "D42", "=D39*10^8/D41", N0, bold=True, fill=KEY)
put(d, "B43", "적정가치 (100원 단위, 원)", bold=True)
put(d, "D43", "=ROUND(D42,-2)", N0, bold=True)
put(d, "B44", "기준주가 (원)")
put(d, "D44", "=" + CM["price"], N0)
put(d, "B45", "기준주가 대비")
put(d, "D45", "=D43/D44-1", P1, bold=True)
put(d, "B46", "투자의견", bold=True)
put(d, "D46", '=IF(D45>0.15,"긍정",IF(D45<-0.15,"부정","중립"))', align="right", bold=True)
note(d, "F46", "적정가치가 기준주가보다 15% 넘게 높으면 긍정, 15% 넘게 낮으면 부정, 그 사이는 중립")

section(d, 48, "4. 영구가치")
tv = [(49, "2031E 세후 영업이익", "=L14+L15", N0, ""), (50, "화재 기대손실", "=L20", N0, ""),
      (51, "재투자율 (영구성장률 / 신규투자 수익률)", f"={CM['tg']}/{CM['ronic']}", P1, "영구 성장에 필요한 투자. 2031년 FCFF를 그대로 연장하지 않고 정상화"),
      (52, "2031년 말 이후 영구가치", f"=(D49+D50)*(1+{CM['tg']})*(1-D51)/(WACC!C11-{CM['tg']})", N0, "(세후 영업이익 - 화재 기대손실) × (1+g) × (1-재투자율) / (WACC-g)"),
      (53, "영구가치 현재가치", "=D52*L24", N0, "연중 할인 기간 4.5년 적용"), (54, "영업가치 중 영구가치 비중", "=D53/D32", P1, ""),
      (55, "영구가치 / 2031E EBITDA", "=D52/(L14+L16)", X1, "비교기업 EV/EBITDA와 비교")]
for r_, lab, f, fmt, ex in tv:
    put(d, f"B{r_}", lab)
    put(d, f"D{r_}", f, fmt, "calc" if "WACC" not in f and "Assum" not in f else None)
    note(d, f"F{r_}", ex)
section(d, 57, "5. 교차검증")
cv = [(58, "화재 기대손실이 주당 가치에 미치는 영향 (원)", f"=(SUMPRODUCT(H20:L20,H24:L24)+D50*(1+{CM['tg']})*(1-D51)/(WACC!C11-{CM['tg']})*L24)*10^8/D41", N0, ""),
      (59, "적정가치 기준 2027E P/E", "=D43/Forecast!H41", X1, ""), (60, "기준주가 기준 2027E P/E", "=D44/Forecast!H41", X1, ""),
      (61, "기준주가 기준 EV / 최근 12개월 EBITDA", "=Peers!N10", X1, ""),
      (62, "기준주가를 설명하는 영구가치 / 정상 이익 (배)", "=(D44*D41/10^8-D29-D31-D38)/L24/(D49+D50)", X1, "아래 계산의 중간값"),
      (63, "기준주가에 반영된 영구성장률", f"={CM['ronic']}/2*((D62+1-1/{CM['ronic']})-SQRT((D62+1-1/{CM['ronic']})^2-4*(D62*WACC!C11-1)/{CM['ronic']}))", P1, "다른 가정을 유지할 때 23,700원이 요구하는 영구성장률")]
for r_, lab, f, fmt, ex in cv:
    put(d, f"B{r_}", lab)
    put(d, f"D{r_}", f, fmt)
    note(d, f"F{r_}", ex)

section(d, 65, "6. 민감도: WACC와 영구성장률 (주당 가치, 원)")
header(d, 66, ["WACC \\ 영구성장률"] + [""] * 5)
for j, dg in enumerate((-0.01, -0.005, 0, 0.005, 0.01)):
    c = put(d, f"{L(3 + j)}66", f"={CM['tg']}+({dg})", P1, bold=True, fill=HEAD)
for i, dw in enumerate((-0.01, -0.005, 0, 0.005, 0.01, 0.014)):
    r_ = 67 + i
    put(d, f"B{r_}", f"=WACC!$C$11+({dw})", P1, bold=True, align="left")
    for j in range(5):
        c = L(3 + j)
        put(d, f"{c}{r_}", f"=(SUMPRODUCT($H$21:$L$21,(1+$B{r_})^(-$H$23:$L$23))+($D$49+$D$50)*(1+{c}$66)*(1-{c}$66/{CM['ronic']})/($B{r_}-{c}$66)*(1+$B{r_})^(-$L$23)+$D$31+$D$38)*10^8/$D$41",
            N0, "calc", fill=KEY if (i == 2 and j == 2) else None, bold=(i == 2 and j == 2))
note(d, "I67", "노란 셀은 기본 가정이며 D42와 같아야 함 (Checks)")
note(d, "I72", "WACC 11.0%는 규모 프리미엄 1.4%p를 더한 경우와 비슷")
d.freeze_panes = "C5"

# ---------------------------------------------------------------- Cases
cs = sheet("Cases", "시나리오와 주요 변수 민감도", "각 블록은 모델 전체를 다시 계산. Cover의 시나리오 선택과 무관하게 항상 같은 조건을 비교",
           [38, 13, 13, 13, 13, 13, 13, 13, 40], "2E7D6B")
BL = [("base", "기본", 1, None, 0, 0, 1, 1, None), ("bear", "약세", 2, None, 0, 0, 1, 1, None), ("bull", "강세", 3, None, 0, 0, 1, 1, None),
      ("fx1240", "환율 1,240원", 1, 1240, 0, 0, 1, 1, None), ("fx1290", "환율 1,290원", 1, 1290, 0, 0, 1, 1, None),
      ("fx1390", "환율 1,390원", 1, 1390, 0, 0, 1, 1, None), ("fx1440", "환율 1,440원", 1, 1440, 0, 0, 1, 1, None),
      ("fxavg", "환율 2026년 1~9월 평균", 1, "=Quarterly!$C$14", 0, 0, 1, 1, None),
      ("g_dn", "기존 사업·Innova 성장률 -2%p", 1, None, -0.02, 0, 1, 1, None), ("g_up", "기존 사업·Innova 성장률 +2%p", 1, None, 0.02, 0, 1, 1, None),
      ("m_dn", "기존 사업 이익률 -2%p", 1, None, 0, -0.02, 1, 1, None), ("m_up", "기존 사업 이익률 +2%p", 1, None, 0, 0.02, 1, 1, None),
      ("nb0", "신사업 투자 후 매출 0", 1, None, 0, 0, 0, 1, None), ("nb3300", "신사업 2031E 매출 3,300억원 (IR 목표)", 1, None, 0, 0, 5, 1, None),
      ("noexp", "증설 미실행 (투자·매출 모두 0)", 1, None, 0, 0, 0, 0, None),
      ("h20", "원가 환율 연동 20%", 1, None, 0, 0, 1, 1, 0.20), ("h50", "원가 환율 연동 50%", 1, None, 0, 0, 1, 1, 0.50)]
header(cs, 4, ["케이스", "주당 가치 (원)", "기본 대비 (원)", "기준주가 대비", "2027E 매출", "2027E 영업이익", "2027E EPS", "2031E 매출", "블록 위치"])
B0, BH = 27, 27
CB = {}
YB = "DEFGH"
for n, (key, nm, case, fx, ga, ma, ns, ex_, hd) in enumerate(BL):
    b = B0 + n * BH
    CB[key] = b
    section(cs, b, f"{n + 1}. {nm}")
    header(cs, b + 1, ["입력", "시나리오", "환율", "성장률 조정", "이익률 조정", "신사업 배율", "증설 실행", "원가 연동"])
    ch = lambda k, j: f"CHOOSE($C${b + 2},Assumptions!${CC['base'][j]}${AR[k]},Assumptions!${CC['bear'][j]}${AR[k]},Assumptions!${CC['bull'][j]}${AR[k]})"
    put(cs, f"B{b + 2}", "값")
    put(cs, f"C{b + 2}", case, "0", "input")
    put(cs, f"D{b + 2}", fx if fx else "=" + ch("fx", 0), N0, None if (fx is None or isinstance(fx, str)) else "input")
    for c, v, f in (("E", ga, P1), ("F", ma, P1), ("G", ns, "0.0"), ("H", ex_, "0")):
        put(cs, f"{c}{b + 2}", v, f, "input")
    put(cs, f"I{b + 2}", hd if hd else "=" + CM["hedge"], P1, "input" if hd else None)
    header(cs, b + 3, ["억원", "2026E 환산"] + A["years"])
    R = {k: b + 4 + i for i, k in enumerate(["m", "bobbin", "high_temp", "wound", "defense_other", "service", "innova", "core", "new", "rev", "dep", "ebit",
                                              "maint", "da", "exp", "fire", "nwc", "fcff", "ni"])}
    for k, t_ in dict(m="기존 사업 영업이익률", **gname, innova="Innova", core="기존 사업 합계 (연결 조정 후)", new="신사업", rev="연결 매출", dep="증설 상각비",
                      ebit="영업이익", maint="유지보수 CAPEX", da="기존 자산 감가상각비", exp="증설 CAPEX", fire="화재 기대손실", nwc="운전자본 증가", fcff="FCFF", ni="순이익").items():
        put(cs, f"B{R[k]}", t_, bold=k in ("rev", "ebit", "fcff"), size=9)
    fr = f"($D${b + 2}/Forecast!$F$45-1)"
    fk = f"($D${b + 2}/Quarterly!$C$14-1)"
    put(cs, f"C{R['m']}", f"=1-(1-Forecast!$C$11)*(1+$I${b + 2}*{fk})/(1+Segments!$J${GT}*{fk})", P1)
    for g in gname:
        put(cs, f"C{R[g]}", f"=Forecast!$G{F[g]}*(1+Segments!$J{G[g]}*{fr})", N0)
    put(cs, f"C{R['innova']}", f"=Forecast!$G{F['innova']}*(1+{fr})", N0)
    put(cs, f"C{R['rev']}", f"=Forecast!$G{F['rev']}", N0)
    put(cs, f"C{R['maint']}", f"={CM['maint']}*C{R['rev']}", N0)
    put(cs, f"C{R['da']}", "=DCF!$G$8*4", N0)
    put(cs, f"C{R['exp']}", f"={CM['exp_4q26']}*$H${b + 2}", N0)
    for j, c in enumerate(YB):
        p = "C" if j == 0 else YB[j - 1]
        put(cs, f"{c}{R['m']}", f"=$C{R['m']}+{ch('m_drift', j)}+$F${b + 2}", P1)
        for g in gname:
            put(cs, f"{c}{R[g]}", f"={p}{R[g]}*(1+{ch(gk[g], j)}+$E${b + 2})", N0)
        put(cs, f"{c}{R['innova']}", f"={p}{R['innova']}*(1+{ch('g_innova', j)}+$E${b + 2})", N0)
        put(cs, f"{c}{R['core']}", f"=SUM({c}{R['bobbin']}:{c}{R['service']})+{ELIM}*{c}{R['innova']}", N0)
        put(cs, f"{c}{R['new']}", f"={ch('new_rev', j)}*$G${b + 2}*$H${b + 2}", N0)
        put(cs, f"{c}{R['rev']}", f"={c}{R['core']}+{c}{R['innova']}+{c}{R['new']}", N0, bold=True)
        put(cs, f"{c}{R['exp']}", f"={ch('exp_capex', j)}*$H${b + 2}", N0)
        put(cs, f"{c}{R['dep']}", f"=SUM($C{R['exp']}:{p}{R['exp']})/{CM['life']}+{c}{R['exp']}/{CM['life']}/2", N0)
        put(cs, f"{c}{R['ebit']}", f"={c}{R['core']}*{c}{R['m']}+{c}{R['innova']}*{ch('m_innova', j)}-{ch('ppa', j)}+{c}{R['new']}*{ch('new_margin', j)}+{ch('new_start', j)}*$H${b + 2}-{c}{R['dep']}", N0, bold=True)
        put(cs, f"{c}{R['maint']}", f"={CM['maint']}*({c}{R['core']}+{c}{R['innova']})", N0)
        put(cs, f"{c}{R['da']}", f"={p}{R['da']}+({p}{R['maint']}-{p}{R['da']})/{CM['da_speed']}", N0)
        put(cs, f"{c}{R['fire']}", f"=({ch('p_fire', 0)}*{CM['fire_major_loss']}*{c}{R['core']}*{c}{R['m']}+{MINOR})*(1-{CM['tax']})", N0)
        put(cs, f"{c}{R['nwc']}", f"={CM['nwc']}*({c}{R['rev']}-{p}{R['rev']})", N0)
        put(cs, f"{c}{R['fcff']}", f"={c}{R['ebit']}*(1-{CM['tax']})+{c}{R['da']}+{c}{R['dep']}+{ch('ppa', j)}-{c}{R['maint']}-{c}{R['exp']}-{c}{R['nwc']}-{c}{R['fire']}", N0, bold=True)
        put(cs, f"{c}{R['ni']}", f"=({c}{R['ebit']}+DCF!$D$34*{CM['fin_yield']})*(1-{CM['tax']})", N0)
    z = b + 23
    header(cs, z, ["가치", "4Q26 FCFF", "예측기간", "영구가치", "순금융자산", "주주가치", "주당 가치 (원)"])
    put(cs, f"B{z + 1}", "억원")
    put(cs, f"C{z + 1}", f"=(Forecast!$F{F['core']}*(1-(1-Forecast!$C$11)*(1+$I${b + 2}*({CM['fx_4q26']}/Quarterly!$C$14-1))/(1+Segments!$J${GT}*({CM['fx_4q26']}/Quarterly!$C$14-1)))+Forecast!$F{F['innova']}*{ch('m_innova', 0)}-Forecast!$C$7/3)*(1-{CM['tax']})+DCF!$G$8-DCF!$G$6-C{R['exp']}", N0)
    put(cs, f"D{z + 1}", f"=SUMPRODUCT(D{R['fcff']}:H{R['fcff']},DCF!$H$24:$L$24)", N0)
    put(cs, f"E{z + 1}", f"=(H{R['ebit']}*(1-{CM['tax']})-H{R['fire']})*(1+{CM['tg']})*(1-DCF!$D$51)/(WACC!$C$11-{CM['tg']})*DCF!$L$24", N0)
    put(cs, f"F{z + 1}", "=DCF!$D$38", N0)
    put(cs, f"G{z + 1}", f"=SUM(C{z + 1}:F{z + 1})", N0)
    put(cs, f"H{z + 1}", f"=G{z + 1}*10^8/DCF!$D$41", N0, bold=True, fill=KEY)
    s = 5 + n
    put(cs, f"B{s}", nm, bold=n < 3, fill=SUB if n < 3 else None)
    for c, f, fmt in (("C", f"=H{z + 1}", N0), ("D", f"=C{s}-$C$5", N0), ("E", f"=C{s}/{CM['price']}-1", P1), ("F", f"=D{R['rev']}", N0), ("G", f"=D{R['ebit']}", N0),
                      ("H", f"=D{R['ni']}*10^8/DCF!$D$41", N0), ("I", f"=H{R['rev']}", N0)):
        put(cs, f"{c}{s}", f, fmt, bold=c == "C", fill=SUB if n < 3 else None)
    cs[f"J{s}"] = f"{b}행"
    cs[f"J{s}"].hyperlink = f"#Cases!B{b}"
    cs[f"J{s}"].font = Font(name=FN, size=9, color="1F5FAE", underline="single")
CS = {k[0]: 5 + n for n, k in enumerate(BL)}
put(cs, "B23", "약세 25%, 기본 50%, 강세 25% 가중 (참고)")
put(cs, "C23", "=C5*0.5+C6*0.25+C7*0.25", N0, bold=True)
note(cs, "D23", "확률은 임의 가정이므로 적정가치 산정에는 쓰지 않음")
note(cs, "B24", "약세·강세는 성장률, 마진, 신사업, 환율, 화재 확률을 함께 변경 (Assumptions 시트)")
cs.freeze_panes = "C5"

# IRR 표
z = B0 + len(BL) * BH + 1
IRR = z
section(cs, z, "투자자 수익률: 3년 보유 (2026년 12월 기준주가 매수, 2029년 말 매도)")
header(cs, z + 1, ["매도 P/E (다음 해 EPS 기준)", "약세", "기본", "강세"])
for i, pe in enumerate((10, 12, 14, 16, 18), z + 2):
    put(cs, f"B{i}", pe, X1, "input", align="left")
    for c, k in (("C", "bear"), ("D", "base"), ("E", "bull")):
        rn = CB[k] + 4 + 18
        eps = lambda col: f"{col}{rn}*10^8/DCF!$D$41"
        put(cs, f"{c}{i}", f"=RATE(3,(Forecast!$G$42+({eps('D')}+{eps('E')})*{CM['payout']})/3,-{CM['price']},$B{i}*{eps('G')})", P1)
note(cs, f"B{z + 8}", "세전, 연환산. 배당은 3년 평균으로 단순화. 차입을 쓰지 않은 상장주식 투자 기준")

# ---------------------------------------------------------------- Peers
pr = sheet("Peers", "비교기업, 거래 사례, 평가방법 변경", "비교기업은 2026년 10~12월 기준으로 날짜가 서로 다름 (P3). 비츠로셀은 이 모델에서 직접 계산",
           [30, 11, 30, 12, 9, 12, 12, 12, 10, 10, 10, 10, 11, 10, 9, 11, 10, 11, 9], "4F6D8F")
header(pr, 4, ["기업", "티커", "사업 중첩", "기준일", "통화", "시가총액", "EV", "매출 (TTM)", "매출총이익률", "영업이익률", "ROE", "ROIC", "EV/EBITDA", "EV/매출", "베타", "차입금/자본", "P/E", "선행 P/E", "출처"])
for i, t in enumerate(peers.itertuples(index=False), 5):
    vals = [t.company, t.ticker, t.overlap, t.date, t.currency, t.market_cap, t.ev, t.revenue_ttm, t.gross_margin, t.op_margin, t.roe, t.roic, t.ev_ebitda, t.ev_sales, t.beta, t.de, t.pe, t.pe_fwd, t.source]
    fmts = [None] * 5 + [N0, N0, N0, P1, P1, P1, P1, X1, '0.00"x"', "0.00", "0.00", X1, X1, None]
    for j, (v, f) in enumerate(zip(vals, fmts)):
        na = isinstance(v, float) and pd.isna(v)
        put(pr, f"{L(2 + j)}{i}", "-" if na else v, f, "input" if f and not na else None, size=9 if j in (2, 3, 4) else 10, align="right" if na else None)
put(pr, "B9", "비교기업 중앙값", bold=True, fill=SUB)
for c, f in zip("JKLMNOPQRS", [P1] * 4 + [X1, '0.00"x"', "0.00", "0.00", X1, X1]):
    put(pr, f"{c}9", f"=MEDIAN({c}5:{c}8)", f, bold=True, fill=SUB)
put(pr, "B10", "비츠로셀 (최근 12개월, 억원)", bold=True, fill=KEY)
V = "Hist_FS!G"
ttm = lambda k, a=None: f"({V}{HF[a or k]}-{HIS(k, 'F')}+{HIS(k, 'D')})"
vz = dict(C="082920 KQ", D="스마트미터, 시추, 방산", E="2026-12-22", F="KRW",
          G=f"={CM['price']}*DCF!D41/10^8", H="=G10-DCF!D38", I=f"={ttm('revenue')}", J=f"={ttm('gross_profit')}/I10", K=f"={ttm('operating_income')}/I10",
          L=f"={ttm('net_income')}/AVERAGE({HBS('equity')},{HBS('equity', 'L')})", M=f"={ttm('operating_income')}*(1-{CM['tax']})/({HBS('equity')}-DCF!D38)",
          N="=H10/C13", O="=H10/I10", P="=" + CM["beta_raw"], Q=0, R=f"=G10/{ttm('net_income')}", S="=DCF!D60", T="D1·모델")
for c, v in vz.items():
    f = dict(G=N0, H=N0, I=N0, J=P1, K=P1, L=P1, M=P1, N=X1, O='0.00"x"', P="0.00", Q="0.00", R=X1, S=X1).get(c)
    put(pr, f"{c}10", v, f, "input" if v == 0 else None, bold=True, fill=KEY, size=9 if c in "DEF" else 10)
section(pr, 12, "비츠로셀 최근 12개월 EBITDA와 거래 사례")
put(pr, "B13", "최근 12개월 EBITDA (억원)")
put(pr, "C13", f"={ttm('operating_income')}+{V}{HF['da']}-({HIS('depreciation', 'F')}+{HIS('amortization', 'F')})+({HIS('depreciation', 'D')}+{HIS('amortization', 'D')})", N0)
header(pr, 15, ["거래", "발표일", "대상", "EV (백만 달러)", "EBITDA", "EV/EBITDA", "출처"])
put(pr, "B16", "EnerSys - Ultralife")
put(pr, "C16", "2026-10-27", size=9)
put(pr, "D16", "염화티오닐·방산 전지. 주당 16달러, 프리미엄 166%", size=9, wrap=True)
pr.row_dimensions[16].height = 30
put(pr, "E16", 320, N0, "input")
put(pr, "F16", 20.7, N1, "input")
put(pr, "G16", "=E16/F16", X1, bold=True)
put(pr, "H16", "P1, P2", size=9)
put(pr, "B17", "비츠로셀 - Innova")
put(pr, "C17", "2025", size=9)
put(pr, "D17", "캐나다 시추용 전지팩 (원화, 억원). 영업이익 기준", size=9, wrap=True)
pr.row_dimensions[17].height = 30
put(pr, "E17", "=" + HBS("innova_price"), N0)
put(pr, "F17", "=" + HBS("innova_op_2025", "L"), N1)
put(pr, "G17", "=E17/F17", X1, bold=True)
put(pr, "H17", "D1. EV/영업이익", size=9)

section(pr, 19, "평가방법별 주당 가치 (원)")
header(pr, 20, ["방법", "낮음", "설명", "높음", "", "중간"])
ff = [("DCF: 약세~강세", f"=Cases!C{CS['bear']}", "시나리오 3개", f"=Cases!C{CS['bull']}", "=DCF!D42"),
      ("DCF: 환율 1,240~1,440원", f"=Cases!C{CS['fx1240']}", "다른 가정 유지", f"=Cases!C{CS['fx1440']}", "=DCF!D42"),
      ("DCF: WACC ±1.0%p", "=DCF!E71", "8.6%~10.6%", "=DCF!E67", "=DCF!E69"),
      ("비교기업 EV/EBITDA", "=(MIN(N5:N8)*C13+DCF!D38)*10^8/DCF!D41", "최소~최대 배수 × 최근 12개월 EBITDA", "=(MAX(N5:N8)*C13+DCF!D38)*10^8/DCF!D41", "=(N9*C13+DCF!D38)*10^8/DCF!D41"),
      ("2027E P/E 10~18배", "=10*Forecast!H41", "7월 보고서의 목표 P/E는 18.5배", "=18*Forecast!H41", "=14*Forecast!H41"),
      ("Ultralife 거래 배수 (경영권 포함)", "=(G16*C13+DCF!D38)*10^8/DCF!D41", "경영권 프리미엄 포함. 소수지분 가치로 쓰지 않음", "=(G16*C13+DCF!D38)*10^8/DCF!D41", "=C26")]
for i, (a, lo, ex, hi, mid) in enumerate(ff, 21):
    put(pr, f"B{i}", a)
    put(pr, f"C{i}", lo, N0)
    put(pr, f"D{i}", ex, size=9, wrap=True)
    put(pr, f"E{i}", hi, N0)
    put(pr, f"G{i}", mid, N0, bold=True)
    pr.row_dimensions[i].height = 26

section(pr, 28, "P/E에서 DCF로 평가방법을 바꾼 이유")
header(pr, 29, ["이유", "수치", "설명"])
why = [("증설 투자가 이익에 드러나지 않음", "=SUM(DCF!H7:L7)+DCF!G7", N0, "1,220억원 투자가 2027~2029년 현금흐름을 줄이지만 P/E에는 상각비로만 천천히 반영"),
       ("순이익이 금융자산 평가손익에 흔들림", "=Quarterly!C20", N0, "3Q26 평가손실 100억원이 순이익 감소의 가장 큰 원인. EPS에 배수를 곱하면 일회성 손익이 증폭"),
       ("순금융자산이 큼", "=DCF!D38/G10", P1, "시가총액 대비 순금융자산 비중. 영업가치와 분리해 평가하는 편이 정확"),
       ("비교기업의 구조가 다름", "=K10-K9", P1, "비츠로셀 영업이익률과 비교기업 중앙값의 차이. 배수는 교차검증에만 사용"),
       ("목표 배수의 근거가 약했음", 18.5, X1, "7월 보고서는 18.5배 × 2027E EPS 1,910원 = 35,000원. EPS 추정이 낮아지면 배수와 이익이 함께 하락")]
for i, (a, v, f, ex) in enumerate(why, 30):
    put(pr, f"B{i}", a, wrap=True, size=9)
    put(pr, f"C{i}", v, f, "input" if v == 18.5 else None, bold=True)
    note(pr, f"D{i}", ex)
    pr.row_dimensions[i].height = 28
pr.freeze_panes = "C5"

section(pr, 36, "이전 보고서와 추정치 비교")
header(pr, 37, ["항목", "2026.07", "", "2026.12.16", "", "이번 모델", "12.16 대비"])
prv = [("2026E 매출 (억원)", 3154, 2975, f"=Forecast!G{F['rev']}"), ("2026E 영업이익", 915, 820, "=Forecast!G36"), ("2026E EPS (원)", 1669, 1360, "=Forecast!G41"),
       ("2027E 매출 (억원)", 3587, 3258, f"=Forecast!H{F['rev']}"), ("2027E 영업이익", 1040, 896, "=Forecast!H36"), ("2027E EPS (원)", 1910, 1578, "=Forecast!H41"),
       ("적정가치 (원)", 35000, 23000, "=DCF!D43"), ("기준주가 (원)", 27500, 25050, "=DCF!D44")]
for i, (a, x, y, v) in enumerate(prv, 38):
    put(pr, f"B{i}", a)
    put(pr, f"C{i}", x, N0, "input")
    put(pr, f"E{i}", y, N0, "input")
    put(pr, f"G{i}", v, N0, bold=True)
    put(pr, f"H{i}", f"=G{i}/E{i}-1", P1)
section(pr, 48, "적정가치 변경 요인 (원)")
header(pr, 49, ["요인", "금액", "설명"])
bg = [("2026.12.16 적정가치 (반올림 전)", 23110, "이전 보고서 민감도 표의 WACC 10.5%, 영구성장률 2.0%"), ("화재 할증 1.0%p 제거", "=-WACC!C26", "이전 보고서 표의 WACC 9.5% 값과 10.5% 값의 차이"),
      ("화재 기대손실을 현금흐름에 반영", "=DCF!D58", "대형 3%, 소형 10% 확률"), ("순금융자산 재계산", "=(DCF!D38-1466)*10^8/DCF!D41", "장기금융상품 260억원 포함, 리스·퇴직급여·소송 차감. 이전 1,466억원"),
      ("환율 1,463원 → 1,340원", f"=C5_", "이번 모델에서 2026년 1~9월 평균 환율을 유지한 경우와의 차이"), ("그 밖의 추정 변경", "=C56-SUM(C50:C54)", "CAPEX, 신사업 지연, 성장률, 영구가치 정상화 등. 나머지 금액"),
      ("이번 모델 (기본 시나리오)", f"=Cases!C{CS['base']}", "")]
for i, (a, v, ex) in enumerate(bg, 50):
    if v == "=C5_":
        v = f"=-Cases!D{CS['fxavg']}"
    put(pr, f"B{i}", a, bold=i in (50, 56), size=9)
    put(pr, f"C{i}", v, N0, "input" if i == 50 else None, bold=i in (50, 56))
    note(pr, f"D{i}", ex)

# ---------------------------------------------------------------- Checks
ck = sheet("Checks", "검증", "모든 항목이 TRUE여야 함. 허용 오차는 항목별 표시", [58, 16, 16, 14, 12, 50], "C00000")
header(ck, 4, ["검증 항목", "값 A", "값 B", "차이", "결과", "설명"])
QS = lambda k, a, b: f"=SUM(Quarterly!{QC[a]}{QR[k]}:{QC[b]}{QR[k]})"
CK = [("재무상태표: 자산 = 부채 + 자본", "=" + HBS("total_assets"), f"={HBS('total_liabilities')}+{HBS('equity')}", .1, "3Q26 원문"),
      ("손익: 매출 - 매출원가 - 판관비 = 영업이익", f"={HIS('revenue', 'C')}-{HIS('cogs', 'C')}-{HIS('sga', 'C')}", "=" + HIS("operating_income", "C"), .1, "3Q26 원문"),
      ("손익: 영업이익 + 영업외손익 = 세전이익", f"={HIS('operating_income', 'C')}+{HIS('nonop', 'C')}", "=" + HIS("pretax", "C"), .1, "3Q26 원문"),
      ("영업외손익 분해 합계 = 손익계산서 (3Q26)", "=Quarterly!C26", "=Quarterly!C27", .1, "주석 30, 31"),
      ("영업외손익 분해 합계 = 손익계산서 (3Q25)", "=Quarterly!D26", "=Quarterly!D27", .1, "주석 30, 31"),
      ("1~3Q26 분기 매출 합계 = 1~9월 매출", QS("revenue", "1Q26", "3Q26"), "=" + HIS("revenue", "D"), 1, "S1과 D1 대조"),
      ("1~3Q26 분기 영업이익 합계 = 1~9월 영업이익", QS("operating_income", "1Q26", "3Q26"), "=" + HIS("operating_income", "D"), 1, "S1과 D1 대조"),
      ("1~4Q25 분기 매출 합계 = 2025년 매출", QS("revenue", "1Q25", "4Q25"), f"=Hist_FS!G{HF['revenue']}", 1, "S1 내부 대조"),
      ("1~4Q25 분기 순이익 합계 = 2025년 순이익", QS("net_income", "1Q25", "4Q25"), f"=Hist_FS!G{HF['net_income']}", 1, "S1 내부 대조"),
      ("제품별 매출 합계 = 연결 매출 (1~9월 26)", f"=Segments!F{TOT}", "=" + HIS("revenue", "D"), 1, "D1"),
      ("제품별 매출 합계 = 연결 매출 (1~9월 25)", f"=Segments!E{TOT}", "=" + HIS("revenue", "F"), 1, "D2"),
      ("제품별 매출 합계 = 연결 매출 (2025)", f"=Segments!D{TOT}", f"=Hist_FS!G{HF['revenue']}", 1, "D1"),
      ("제품별 매출 합계 = 연결 매출 (2024)", f"=Segments!C{TOT}", f"=Hist_FS!F{HF['revenue']}", 1, "D1"),
      ("2025년 말 재고: S2 = D1", f"=Hist_FS!G{HF['inventory']}", "=" + HBS("inventory", "L"), 1, "시장 데이터와 원문 대조"),
      ("2025년 말 자본: S2 = D1", f"=Hist_FS!G{HF['equity']}", "=" + HBS("equity", "L"), 1, "시장 데이터와 원문 대조"),
      ("2026E 매출 = 1~9월 + 4Q26E", f"=Forecast!G{F['rev']}", f"=Forecast!E{F['rev']}+Forecast!F{F['rev']}", .1, ""),
      ("Forecast 1~9월 매출 = 원문", f"=Forecast!E{F['rev']}", "=" + HIS("revenue", "D"), 1, ""),
      ("증설 CAPEX 합계 = 회사 계획", "=SUM(DCF!G7:L7)", "=1220", .5, "N1. 가정을 바꾸면 FALSE가 될 수 있음"),
      ("주주가치 = 영업가치 + 순금융자산", "=DCF!D39", "=SUM(DCF!D29:D31)+SUM(DCF!D34:D37)", .1, ""),
      ("민감도 표 중앙값 = DCF 주당 가치", "=DCF!E69", "=DCF!D42", 1, ""),
      ("Cases 블록 = DCF (선택한 시나리오)", f"=INDEX(Cases!C5:C7,{CASE})", "=DCF!D42", 1, "두 경로로 계산한 값 대조"),
      ("적정가치 변경 요인 합계 = 이번 값", "=SUM(Peers!C50:C55)", "=Peers!C56", 1, ""),
      ("WACC가 영구성장률보다 5%p 이상 높음", "=WACC!C11", f"={CM['tg']}+0.05", None, "영구가치 폭주 방지")]
for i, (a, x, y, tol, ex) in enumerate(CK, 5):
    pc = tol is None
    put(ck, f"B{i}", a)
    put(ck, f"C{i}", x, P1 if pc else N1)
    put(ck, f"D{i}", y, P1 if pc else N1)
    put(ck, f"E{i}", f"=C{i}-D{i}", P1 if pc else '#,##0.00;(#,##0.00);"-"')
    put(ck, f"F{i}", f"=C{i}>D{i}" if pc else f"=ABS(E{i})<={tol}", align="center", bold=True)
    put(ck, f"G{i}", ex + (f" | 허용 오차 {tol}" if tol else ""), size=9)
e = 4 + len(CK)
put(ck, f"B{e + 2}", "전체 결과", bold=True, fill=HEAD)
put(ck, f"C{e + 2}", f'=IF(COUNTIF(F5:F{e},TRUE)=ROWS(F5:F{e}),"모두 통과",COUNTIF(F5:F{e},FALSE)&"건 확인 필요")', bold=True, fill=HEAD)
ck.conditional_formatting.add(f"F5:F{e}", CellIsRule(operator="equal", formula=["FALSE"], fill=PatternFill("solid", bgColor="F8D7DA"), font=Font(color="B00020", bold=True)))
ck.conditional_formatting.add(f"F5:F{e}", CellIsRule(operator="equal", formula=["TRUE"], font=Font(color="1B7F4B", bold=True)))
ck.freeze_panes = "B5"

# ---------------------------------------------------------------- Cover
put(cover, "B4", "선택", bold=True, fill=HEAD)
put(cover, "C4", "번호", bold=True, fill=HEAD, align="center")
put(cover, "B5", "시나리오 (1 기본, 2 약세, 3 강세)", bold=True)
put(cover, "C5", 1, "0", "input", bold=True, fill=KEY, align="center", size=12)
put(cover, "D5", '=CHOOSE(C5,"기본","약세","강세")', bold=True, align="center")
note(cover, "E5", "노란 칸의 번호를 바꾸면 아래 결과가 바뀝니다")
dv = DataValidation(type="list", formula1='"1,2,3"', allow_blank=False)
cover.add_data_validation(dv)
dv.add("C5")
section(cover, 7, "결과 (선택한 시나리오)")
res = [("적정가치 (원)", "=DCF!D43", N0), ("기준주가 (원, 2026년 12월 22일)", "=DCF!D44", N0), ("기준주가 대비", "=DCF!D45", P1), ("투자의견", "=DCF!D46", None), ("WACC", "=WACC!C11", P1),
       ("영구성장률", "=" + CM["tg"], P1), ("영업가치 (억원)", "=DCF!D32", N0), ("순금융자산 (억원)", "=DCF!D38", N0), ("주주가치 (억원)", "=DCF!D39", N0), ("모델 검증", f"=Checks!C{e + 2}", None)]
for i, (a, f, fmt) in enumerate(res, 8):
    put(cover, f"B{i}", a, bold=i in (8, 11, 17))
    put(cover, f"C{i}", f, fmt, bold=i in (8, 11, 17), align="right", fill=KEY if i == 8 else None)
section(cover, 19, "실적 추정 (선택한 시나리오, 억원)")
header(cover, 20, ["항목", "2025A", "2026E", "2027E", "2028E", "2029E"])
for i, (a, rr, fmt) in enumerate([("매출", F["rev"], N0), ("증가율", F["yoy"], P1), ("영업이익", 36, N0), ("영업이익률", 37, P1), ("순이익", 40, N0), ("EPS (원)", 41, N0)], 21):
    put(cover, f"B{i}", a, bold=rr in (F["rev"], 36))
    for c, s in zip("CDEFG", "DGHIJ"):
        put(cover, f"{c}{i}", f"=Forecast!{s}{rr}", fmt)
section(cover, 28, "시나리오와 환율 (항상 세 시나리오 표시)")
header(cover, 29, ["케이스", "주당 가치 (원)", "기준주가 대비", "2027E 영업이익", "2031E 매출"])
for i, k in enumerate(("bear", "base", "bull", "fx1240", "fx1440"), 30):
    put(cover, f"B{i}", f"=Cases!B{CS[k]}", kind="calc")
    for c, s, fmt in (("C", "C", N0), ("D", "E", P1), ("E", "G", N0), ("F", "I", N0)):
        put(cover, f"{c}{i}", f"=Cases!{s}{CS[k]}", fmt)
section(cover, 36, "사용 방법")
use = ["1. 파란 글씨는 입력값, 검은 글씨는 계산식, 초록 글씨는 다른 시트에서 가져온 값", "2. 가정은 Assumptions 시트에서만 바꾸면 되고, 기본·약세·강세 열을 각각 수정 가능",
       "3. 가정을 바꾼 뒤 Checks 시트에서 모든 항목이 TRUE인지 확인", "4. 모든 입력값에는 출처 번호가 있으며 Sources 시트에서 원문 주소를 확인",
       "5. OpenDART API는 키가 없어 실행하지 못함. 공시 수치는 DART 원문 화면에서 옮긴 뒤 합계로 대조"]
for i, t in enumerate(use, 37):
    note(cover, f"B{i}", t)
section(cover, 43, "시트 구성")
desc = [("Sources", "출처 목록과 원문 주소"), ("Hist_FS", "2021~2025 연간, 3Q26 원문 재무제표와 주석"), ("Quarterly", "11개 분기 실적, 3Q26 영업외손익 분해"), ("Segments", "제품별 매출, 고정환율 성장률"),
        ("Assumptions", "모든 가정과 근거"), ("Forecast", "매출·이익·EPS 추정"), ("WACC", "할인율과 베타 교차검증"), ("DCF", "CAPEX, FCFF, 주주가치, 민감도"), ("Cases", "시나리오 3개, 변수별 14개, 투자자 수익률"),
        ("Peers", "비교기업, 거래 사례, 평가방법 변경 이유"), ("Checks", f"{len(CK)}개 자동 검증")]
for i, (a, t) in enumerate(desc, 44):
    put(cover, f"B{i}", a)
    cover[f"B{i}"].hyperlink = f"#{a}!A1"
    cover[f"B{i}"].font = Font(name=FN, size=10, color="1F5FAE", underline="single")
    note(cover, f"C{i}", t)
cover.conditional_formatting.add("C17", FormulaRule(formula=['$C$17<>"모두 통과"'], fill=PatternFill("solid", bgColor="F8D7DA")))

from openpyxl.chart import BarChart, Reference
from openpyxl.drawing.text import CharacterProperties
from openpyxl.chart.label import DataLabelList


def bar(title, ws_ref, minc, maxc, row, cat_row, anchor, color, w, h, vertical=False, rows=None):
    ch_ = BarChart()
    ch_.type = "bar" if vertical else "col"
    if vertical:
        ch_.add_data(Reference(ws_ref, min_col=minc, min_row=rows[0], max_row=rows[1]))
        ch_.set_categories(Reference(ws_ref, min_col=2, min_row=rows[0], max_row=rows[1]))
    else:
        ch_.add_data(Reference(ws_ref, min_col=minc, max_col=maxc, min_row=row, max_row=row), from_rows=True)
        ch_.set_categories(Reference(ws_ref, min_col=minc, max_col=maxc, min_row=cat_row, max_row=cat_row))
    ch_.title = title
    ch_.title.tx.rich.p[0].r[0].rPr = CharacterProperties(sz=1000, b=True)
    ch_.title.overlay = False
    ch_.legend = None
    ch_.roundedCorners = False
    ch_.x_axis.delete = ch_.y_axis.delete = False
    ch_.y_axis.majorGridlines = None
    ch_.y_axis.numFmt = "#,##0"
    ch_.y_axis.delete = True
    ch_.gapWidth = 60
    ser = ch_.series[0]
    ser.graphicalProperties.solidFill = color
    ser.graphicalProperties.line.solidFill = color
    ser.dLbls = DataLabelList()
    ser.dLbls.showVal = True
    ser.dLbls.numFmt = "#,##0"
    for a_ in ("showSerName", "showCatName", "showLegendKey", "showPercent"):
        setattr(ser.dLbls, a_, False)
    ch_.width, ch_.height = w, h
    cover.add_chart(ch_, anchor)


bar("연결 매출 (억원, 2026E~2031E)", fc, 7, 12, F["rev"], 17, "E7", "257DE0", 8.7, 6.2)
bar("영업이익 (억원, 2026E~2031E)", fc, 7, 12, 36, 31, "H7", "257DE0", 9.5, 6.2)

# 표 안의 빈 칸에도 밑줄을 이어 준다
for ws_ in wb.worksheets:
    for row in ws_.iter_rows(min_row=5):
        used = [c.column for c in row if c.border.bottom is not None and c.border.bottom.style]
        for c in row:
            if used and min(used) < c.column < max(used) and not (c.border.bottom and c.border.bottom.style) and not (ws_.title == "Hist_FS" and c.column == 8):
                c.border = Border(bottom=thin)

OUT.parent.mkdir(exist_ok=True)
# 보고서와 테스트가 셀 위치를 하드코딩하지 않도록 색인을 저장
json.dump(dict(F=F, G=G, CS=CS, CB=CB, IS=IS, BS=BS, HF=HF, AR=AR, CM={k: v.split("$")[-1] for k, v in CM.items()}, O=O, GT=GT, TOT=TOT, IRR=IRR, CHK=[5, e]), open(ROOT / "model" / "cell_map.json", "w"), indent=1)
wb.save(OUT)
print("saved", OUT, wb.sheetnames)
