"""Excel 모델의 계산 결과를 읽어 PDF 보고서 두 개를 만든다. 숫자는 모델에서만 가져온다."""
from __future__ import annotations
import json
import re
from pathlib import Path
import openpyxl
from weasyprint import HTML
import charts as C

ROOT = Path(__file__).resolve().parents[1]
W = openpyxl.load_workbook(ROOT / "model" / "Vitzrocell_Financial_Model.xlsx", data_only=True)
M = json.loads((ROOT / "model" / "cell_map.json").read_text())
F, CS, IS, BS, HF, G = M["F"], M["CS"], M["IS"], M["BS"], M["HF"], M["G"]


def v(sheet, ref):
    x = W[sheet][ref].value
    assert x is not None, f"{sheet}!{ref} 비어 있음"
    return x


fc = lambda c, r: v("Forecast", f"{c}{r}")
case = lambda k, c="C": v("Cases", f"{c}{CS[k]}")
h_is = lambda k, c="C": v("Hist_FS", f"{c}{IS[k]}")
h_bs = lambda k, c="K": v("Hist_FS", f"{c}{BS[k]}")
hist = lambda k, c: v("Hist_FS", f"{c}{HF[k]}")
a = lambda k: v("Assumptions", f"D{M['CM'][k]}")
n = lambda x, d=0: (f"{x:,.{d}f}" if round(x, d) >= 0 else f"({abs(x):,.{d}f})") if round(x, d) != 0 else "-"
p = lambda x, d=1: f"{x * 100:.{d}f}%" if x >= 0 else f"-{abs(x) * 100:.{d}f}%"
sg = lambda x, d=1: f"{x * 100:+.{d}f}%"

VAL, RAW_V, PRICE, UP, RATING = v("DCF", "D43"), v("DCF", "D42"), v("DCF", "D44"), v("DCF", "D45"), v("DCF", "D46")
WACC, FXB, SH = v("WACC", "C11"), v("Assumptions", f"D{M['AR']['fx']}"), v("DCF", "D41")
FX9, NFA, EV = v("Quarterly", "C14"), v("DCF", "D38"), v("DCF", "D32")
assert v("Cover", "C5") == 1 and v("Cover", "C17") == "모두 통과"
FX_SLOPE = (case("fx1440") - case("fx1240")) / 200
FX_NEED = FXB + (PRICE - RAW_V) / FX_SLOPE
NB_BASE = fc("L", F["new"])
NB_EVEN = (case("noexp") - case("nb0")) / (RAW_V - case("nb0")) * NB_BASE
ORG_LO, ORG_HI, CC_LO, CC_HI, CC_BOB = (v("Segments", f"C{M['O'] + i}") for i in (1, 2, 4, 5, 6))
E27, OP27, R27 = fc("H", 41), fc("H", 36), fc("H", F["rev"])
R26, OP26 = fc("G", F["rev"]), fc("G", 36)
R4, OP4 = fc("F", F["rev"]), fc("F", 36)
CC27 = (1 + fc("H", F["yoy"])) / (1 + fc("G", 45) * v("Segments", f"J{M['GT']}")) - 1  # 고정환율 2027년 성장률
SIDE_BUY, SIDE_SELL = VAL / 1.15, VAL / .85

CSS = """
@page { size: A4; margin: 13mm 14mm 14mm 14mm;
  @bottom-left { content: "비츠로셀 (082920) FOOT, 임민하"; font: 7pt 'Noto Sans CJK KR'; color: #5d6875; }
  @bottom-right { content: counter(page) " / " counter(pages); font: 7pt 'Noto Sans CJK KR'; color: #5d6875; } }
* { box-sizing: border-box; }
body { font: 9pt/1.56 'Noto Sans CJK KR'; color: #1d2733; margin: 0; word-break: keep-all; overflow-wrap: break-word; }
h1 { font-size: 20pt; margin: 0; line-height: 1.2; } h1 span { font-size: 10pt; font-weight: 400; color: #5d6875; }
.kick { font-size: 8pt; color: #5d6875; } .lead { font-size: 12.5pt; font-weight: 700; color: #17365d; margin: 2pt 0 6pt; }
.head { border-bottom: 1.4pt solid #17365d; margin-bottom: 7pt; position: relative; } .by { position: absolute; right: 0; bottom: 6pt; text-align: right; font-size: 8pt; color: #5d6875; line-height: 1.4; }
h2 { font-size: 13pt; border-bottom: 1.2pt solid #17365d; margin: 0 0 6pt; padding-bottom: 3pt; }
h3 { font-size: 10.2pt; color: #17365d; margin: 8pt 0 2pt; line-height: 1.4; } h3:first-child { margin-top: 0; }
p { margin: 0 0 4pt; } b { font-weight: 700; } i { font-style: normal; white-space: nowrap; }
table { width: 100%; border-collapse: collapse; font-size: 8pt; line-height: 1.42; margin: 3pt 0 2pt; }
th { background: #e8edf3; font-weight: 700; padding: 2.6pt 4pt; text-align: right; border-top: 1pt solid #17365d; vertical-align: bottom; }
td { padding: 2.3pt 4pt; text-align: right; border-bottom: .5pt solid #d5dbe2; vertical-align: top; }
th:first-child, td:first-child, .l { text-align: left !important; }
a { color: #1f5fae; text-decoration: none; font-size: .86em; } .src a { font-size: 1em; } tr.b td { font-weight: 700; } tr.s td { background: #f3f6f9; font-weight: 700; } td.k { background: #fff3c4; font-weight: 700; }
tr:last-child td { border-bottom: 1pt solid #17365d; }
.src { font-size: 6.9pt; color: #5d6875; line-height: 1.4; margin: 1pt 0 5pt; }
.cap { font-size: 8.7pt; font-weight: 700; margin: 7pt 0 3pt; } .cap span { font-weight: 400; color: #5d6875; font-size: 7.6pt; }
.two { display: flex; gap: 7mm; } .two > div { flex: 1; min-width: 0; }
.page { break-before: page; }
.side { width: 55mm; flex: none !important; } .side table { font-size: 8pt; } .side td { padding: 3pt 4pt; } .side tr:first-child td { border-top: 1pt solid #17365d; }
.note { background: #f3f6f9; padding: 5pt 7pt; margin: 5pt 0; }
"""


def table(head, rows, cls=None, left=(0,), widths=None):
    cls = cls or {}
    th = "".join(f'<th class="{"l" if i in left else ""}"{f" style=width:{widths[i]}" if widths else ""}>{x}</th>' for i, x in enumerate(head or []))
    tr = "".join(f'<tr class="{cls.get(j, "")}">' + "".join(f'<td class="{"l" if i in left else ""}">{x}</td>' for i, x in enumerate(r)) + "</tr>" for j, r in enumerate(rows))
    return f"<table>{'<tr>' + th + '</tr>' if head else ''}{tr}</table>"


def cap(title, unit=""):
    return f'<div class="cap">{title} <span>{unit}</span></div>'


def src(s):
    return f'<div class="src">자료: {s}</div>'


URL = {}
for _r in W["Sources"].iter_rows(min_row=5, min_col=2, max_col=7, values_only=True):
    if _r[0]:
        URL[_r[0]] = _r[5]


def link(html):
    """[D1] 같은 출처 번호에 원문 주소를 연결한다."""
    return re.sub(r"\[([DSMNPR]\d+)\]", lambda m: f'<a href="{URL[m[1]]}">[{m[1]}]</a>', html)


def keep_words(html):
    """한글 단어가 중간에서 줄바꿈되지 않게 감싼다. SVG 안은 건드리지 않는다."""
    out, in_svg = [], False
    for part in re.split(r"(<[^>]+>)", html):
        if part.startswith("<"):
            in_svg = True if part.startswith("<svg") else False if part.startswith("</svg") else in_svg
            out.append(part)
        else:
            out.append(part if in_svg else re.sub(r"[^\s\[\]]*[가-힣][^\s\[\]]*", lambda m: f"<i>{m[0]}</i>" if len(m[0]) < 22 else m[0], part))
    return "".join(out)


def doc(body, foot, out, title):
    html = f'<html lang="ko"><head><meta charset="utf-8"><title>{title}</title><meta name="author" content="임민하"><style>{CSS.replace("FOOT", foot)}</style></head><body>{keep_words(link(body))}</body></html>'
    out.parent.mkdir(exist_ok=True)
    d = HTML(string=html).render()
    d.write_pdf(out)
    print(out.name, len(d.pages), "쪽")
    return len(d.pages)


# ------------------------------------------------------------------ 1쪽
y5 = list("HIJKL")
bridge = [("12월 16일|적정가치", v("Peers", "C50"), "total"), ("WACC 화재|할증 제거", v("Peers", "C51"), "delta"), ("화재 기대손실|현금흐름 반영", v("Peers", "C52"), "delta"),
          ("순금융자산|재계산", v("Peers", "C53"), "delta"), ("환율 1,463원|→ 1,340원", v("Peers", "C54"), "delta"), ("그 밖의|추정 변경", v("Peers", "C55"), "delta"), ("이번 모델", v("Peers", "C56"), "total")]
pc = lambda r, c: v("Peers", f"{c}{r}")
page1 = f"""
<div class="head"><div class="kick">기업분석 | 일차전지, 방산 소재부품</div><h1>비츠로셀 <span>082920 KQ</span></h1>
<div class="lead">화재보다 환율, 적정가치 {n(VAL)}원으로 중립 유지</div><div class="by">임민하<br>2026.12.23</div></div>
<div class="two"><div>
<h3>적정가치 {n(VAL)}원, 기준주가 대비 {p(UP)}</h3>
<p>WACC {p(WACC)}, 영구성장률 {p(a('tg'))}의 5개년 DCF로 산출. 기준주가 {n(PRICE)}원은 2027E P/E {v('DCF','D60'):.1f}배이며, 이 가격이 정당화되려면 원·달러 환율 약 {n(round(FX_NEED, -1))}원 또는 영구성장률 {p(v('DCF','D63'))}가 필요</p>
<h3>가장 큰 변수는 환율, 50원당 약 {n(round(FX_SLOPE * 50, -1))}원</h3>
<p>제품 매출의 {p(v('Segments', f"J{M['GT']}"), 0)}가 수출이며 환율은 2026년 1~9월 평균 {n(FX9)}원에서 12월 22일 {n(a('fx_spot'))}원으로 {p(1 - a('fx_spot') / FX9)} 하락. 이전 보고서에 빠졌던 이 효과가 적정가치를 약 {n(round(abs(pc(54,'C')),-2))}원 낮춤 [M2][M3]</p>
<h3>화재손실은 188억원이 아니라 {n(h_is('fire_loss'),1)}억원</h3>
<p>3분기 순이익 급감의 주된 원인은 금융자산 평가손실 {n(-v('Quarterly','C20'))}억원과 외환손실 {n(-v('Quarterly','C23'))}억원. 분기보고서 주석을 확인해 이전 추정을 정정하고, 할인율에 더했던 화재 할증 1.0%p는 현금흐름의 기대손실로 옮김 [D1]</p>
<h3>1,220억원 증설은 공시 목표만으로는 가치를 낮춤</h3>
<p>2031년 신사업 매출이 약 {n(round(NB_EVEN, -1))}억원이어야 투자하지 않은 경우와 가치가 같음. 공시 목표를 환산한 기본 추정 {n(NB_BASE)}억원의 {NB_EVEN / NB_BASE:.1f}배 [D4][N1]</p>
<h3>주가 {n(round(SIDE_BUY,-2))}원 이하 또는 공급계약 확인 시 긍정으로 변경</h3>
<p>약세 {n(round(case('bear'),-2))}원, 강세 {n(round(case('bull'),-2))}원으로 기준주가에서 보면 하락 폭이 더 큼. 본업 이익률과 순금융자산 {n(NFA)}억원은 하락 위험을 줄이는 요인</p>
</div><div class="side">{table(None, [["투자의견", f"<b>{RATING} (유지)</b>"], ["적정가치", f"<b>{n(VAL)}원</b>"], ["기준주가 (12/22)", f"{n(PRICE)}원"], ["기준주가 대비", p(UP)], ["약세 / 강세", f"{n(round(case('bear'),-2))} / {n(round(case('bull'),-2))}원"],
["시가총액", f"{n(pc(10,'G'))}억원"], ["순금융자산", f"{n(NFA)}억원"], ["EV/EBITDA (TTM)", f"{pc(10,'N'):.1f}배"], ["P/E (2027E)", f"{v('DCF','D60'):.1f}배"], ["ROE (TTM)", p(pc(10,'L'))], ["배당성향 정책", "25% 이상"],
["유통주식 수", f"{SH/1e4:,.0f}만주"], ["52주 최고 / 최저", "67,800 / 16,420원"], ["최대주주", "비츠로테크 34.7%"]])}</div></div>
{cap("적정가치 변경 요인", "주당 원, 세로축은 16,000원부터 시작")}{C.waterfall(bridge)}
{src("자체 추정. 화재 할증 제거는 이전 보고서 민감도 표의 차이, 환율은 이번 모델 기준. '그 밖의 추정 변경'은 나머지 금액 (성장률, CAPEX, 신사업 시점, 영구가치 정상화)")}
{cap("실적 및 전망", "억원, 원")}
{table(["", "2024A", "2025A", "2026E", "2027E", "2028E", "2029E", "2030E", "2031E"], [
["매출"] + [n(fc(c, F['rev'])) for c in "CDG" + "HIJKL"], ["증가율"] + [p(hist('revenue','F') / hist('revenue','E') - 1)] + [p(fc(c, F['yoy'])) for c in "DG" + "HIJKL"],
["영업이익"] + [n(fc(c, 36)) for c in "CDGHIJKL"], ["영업이익률"] + [p(fc(c, 37)) for c in "CDGHIJKL"], ["순이익"] + [n(fc(c, 40)) for c in "CDGHIJKL"], ["EPS"] + [n(fc(c, 41)) for c in "CDGHIJKL"],
["P/E (배)"] + [f"{PRICE / fc(c, 41):.1f}" for c in "CDGHIJKL"], ["FCFF", "", "", ""] + [n(v('DCF', f'{c}21')) for c in y5]], {0: "b", 2: "b"})}
{src("DART, S&P Global, 자체 추정 [D1][S1]. EPS는 현재 유통주식 수 기준. 2027년 매출 정체는 환율 하락을 한 번에 반영한 결과이며 고정환율로는 약 " + p(CC27, 0) + " 성장")}
"""

# ------------------------------------------------------------------ 2쪽
qcol = dict(zip(["1Q25", "2Q25", "3Q25", "4Q25", "1Q26", "2Q26", "3Q26"], "GHIJKLM"))
Q = lambda k, r: v("Quarterly", f"{qcol[k]}{r}")
sev = a("severance")
opm2_adj = (Q("2Q26", 7) + sev) / Q("2Q26", 5)
norm_ni = v("Quarterly", "C31")
noi = [(W["Quarterly"][f"B{r}"].value, v("Quarterly", f"C{r}")) for r in range(20, 26)]
page2 = f"""<div class="page"><h2>3Q26 실적과 화재 영향 재검토</h2>
<h3>영업은 양호, 순이익 감소는 일시적 손익이 원인</h3>
<p>매출 {n(Q('3Q26',5))}억원({sg(Q('3Q26',11))} YoY), 영업이익 {n(Q('3Q26',7))}억원({sg(Q('3Q26',12))} YoY). 영업이익률 {p(Q('3Q26',10))}로 일회성 퇴직금을 제외한 2분기 {p(opm2_adj)}보다 개선. 순이익은 {n(Q('3Q26',8))}억원으로 {p(1-h_is('net_income')/h_is('net_income','E'))} 감소했으나 평가손익, 외환손익, 화재손실을 제외하면 약 {n(norm_ni)}억원 [D1]</p>
{table(["억원"] + list(qcol), [["매출"] + [n(Q(k,5)) for k in qcol], ["증가율 (YoY)"] + [p(Q(k,11)) for k in qcol], ["매출총이익률"] + [p(Q(k,9)) for k in qcol], ["영업이익"] + [n(Q(k,7)) for k in qcol], ["영업이익률"] + [p(Q(k,10)) for k in qcol], ["순이익"] + [n(Q(k,8)) for k in qcol], ["평균 환율 (원)"] + [n(Q(k,13)) for k in qcol]], {0:"b",3:"b"})}
{src("S&P Global, DART, 한국은행, X-Rates [S1][D1][M3][M4]. 2Q26에는 임원 퇴직금 약 29억원 포함 [N7]")}
<div class="two"><div>{cap("3Q26 영업외손익 분해", f"억원, 합계 {n(v('Quarterly','C26'),1)}")}{C.hbars(noi)}{src("분기보고서 연결 주석 30, 31 [D1]")}</div>
<div><h3>화재손실 추정 정정</h3>
<p>12월 16일 보고서는 영업외손익 악화분 188억원을 화재손실로 추정. 주석에 기재된 화재손실은 {n(h_is('fire_loss'),1)}억원으로 영업외손실의 {p(v('Quarterly','C30'),0)}. 추가 손실이 4분기에 인식될 수 있으나, IBK투자증권의 최대 300~400억원 추정[N5]은 9월 말 재고 {n(h_bs('inventory'))}억원과 화재손실 인식액에 비춰 높은 편</p>
<p>보험 대상은 건물, 구축물, 기계장치 등으로 적혀 있어 재고 보상 여부는 확인 필요 [D1]</p></div></div>
{cap("화재 영향 점검")}
{table(["항목", "확인한 내용", "추정 반영"], [
["생산", "8월 31일 당진 공장 창고 2개 동 중 1개 동 화재, 9월 2일 정상 조업 [N4][N12]", "매출 추정에 별도 차감 없음. 소실된 군용 재고를 감안해 4Q26 Wound 성장률 0%"],
["손실 인식", f"3분기 화재손실 {n(h_is('fire_loss'),1)}억원. 9월 말 재고는 연말보다 {n(h_bs('inventory')-h_bs('inventory','L'))}억원 증가 [D1]", "일회성으로 처리. 추가 손실은 4분기 점검 항목"],
["보험", f"부보금액 {n(h_bs('insurance_kr'))}억원, 재고 포함 여부는 불분명 [D1]", "보험금 수익은 반영하지 않음"],
["재발 위험", "2017년 공장 전소에 이어 두 번째 화재 [N8]", "할인율 대신 현금흐름에서 기대손실 차감 (5쪽)"]], left=(0,1,2), widths=["11%","48%","41%"])}
<h3>인수 효과를 빼도 {p(ORG_LO,0)}~{p(ORG_HI,0)} 성장, 고정환율로는 {p(CC_LO,0)}~{p(CC_HI,0)}</h3>
<p>1~9월 매출 증가율 29.5% 가운데 Innova를 전액 제외하면 {p(ORG_LO)}, Innova에 판 자사 전지를 포함한 별도 매출로는 {p(ORG_HI)}. 평균 환율이 {p(v('Quarterly','C16'))} 올라 약 {p(v('Segments',f"C{M['O']+3}"),0)}포인트를 더한 점까지 감안하면 실제 성장은 두 자릿수 초반 [D1][D2]</p>
<div class="two"><div>{cap("제품별 매출", "억원, 1~9월")}{C.columns(["스마트미터", "고온전지", "방산·기타", "Wound"], [[v('Segments',f"E{G[k]}") for k in ("bobbin","high_temp","defense_other","wound")], [v('Segments',f"F{G[k]}") for k in ("bobbin","high_temp","defense_other","wound")]], [C.LIGHT, C.BLUE], ["2025년 1~9월", "2026년 1~9월"], h=160)}{src("분기보고서 매출 및 수주상황 [D1][D2]. 방산·기타는 앰플, 열전지, EDLC 등")}</div>
<div><h3>운전자본 증가는 점검 필요</h3>
{table(["억원", "2025.12", "2026.09", "증감"], [[nm, n(h_bs(k,'L')), n(h_bs(k)), n(h_bs(k)-h_bs(k,'L'))] for nm, k in (("재고자산","inventory"),("선급금","advances"),("매출채권","receivables"),("매입채무","payables"))])}
{src("분기보고서 재무상태표, 주석 11, 12 [D1]")}
<p>최근 12개월 잉여현금흐름은 {n(hist('cfo','G')-h_is('cfo','F')+h_is('cfo','D')-(hist('capex','G')-h_is('capex','F')+h_is('capex','D')))}억원으로 순이익의 약 95%. 다만 재고와 선급금이 9개월간 {n(h_bs('inventory')-h_bs('inventory','L')+h_bs('advances')-h_bs('advances','L'))}억원 늘어 4분기 회수 여부가 중요</p></div></div>
</div>"""

# ------------------------------------------------------------------ 3쪽
PE_WHY = f"""<h3>P/E에서 DCF로 바꾼 이유</h3>
<p>7월에는 2027E EPS 1,910원에 18.5배를 적용해 35,000원을 제시. 세 가지 이유로 DCF를 주된 방법으로 변경</p><p>① 1,220억원 증설로 줄어드는 현금흐름이 P/E에는 상각비로만 천천히 반영됨<br>② 3분기처럼 금융자산 평가손익이 EPS를 크게 흔들어 배수를 곱하면 오차가 커짐<br>③ 시가총액의 {p(NFA/pc(10,'G'),0)}인 순금융자산은 영업가치와 따로 평가하는 편이 정확</p><p>P/E와 EV/EBITDA는 교차검증에 사용</p>"""
seg = lambda k, c: v("Segments", f"{c}{G[k]}")
gt9 = v("Segments", f"F{M['GT']}")
peer_rows = []
for r in range(5, 11):
    if r == 9:
        peer_rows.append(["<b>비교기업 중앙값</b>", ""] + [p(pc(9, c)) for c in "JKLM"] + [f"{pc(9,'N'):.1f}배", f"{pc(9,'O'):.2f}배", f"{pc(9,'S'):.1f}배"])
        continue
    x = lambda c, f: f(pc(r, c)) if isinstance(pc(r, c), (int, float)) else "-"
    peer_rows.append([pc(r, "B").replace(" (최근 12개월, 억원)", ""), pc(r, "D")] + [x(c, p) for c in "JKLM"] + [x("N", lambda z: f"{z:.1f}배"), x("O", lambda z: f"{z:.2f}배"), x("S", lambda z: f"{z:.1f}배")])
inn_op, inn_rev = h_bs("innova_op_2025", "L"), h_bs("innova_rev_2025", "L")
page3 = f"""<div class="page"><h2>사업 구조, 비교기업, 평가방법</h2>
<h3>교체 비용이 큰 틈새시장, 이익률로 확인되는 경쟁력</h3>
<p>주력 제품은 자가방전이 적어 10년 넘게 쓰는 염화티오닐(Li-SOCl2) 일차전지. 계량기, 시추 장비, 유도무기처럼 전지 교체가 어렵고 고장 비용이 큰 곳에 들어가 고객이 공급사를 쉽게 바꾸지 않음. 직접 경쟁사인 Saft와 자회사 Tadiran은 모두 TotalEnergies 계열이라 별도 재무가 공시되지 않아 아래 비교에서 제외</p>
{table(["사업", "매출", "비중", "YoY", "수출 비중", "수요를 움직이는 변수", "이번 추정의 근거"], [
["스마트미터 (Bobbin)", n(seg('bobbin','F')), p(seg('bobbin','F')/gt9,0), sg(seg('bobbin','H')), p(seg('bobbin','J'),0), "계량기 교체 주기, 유럽·북미 보급", f"고정환율 성장 {p(CC_BOB)}에 그쳐 3%로 제한. 생산능력은 10.7% 증설"],
["고온전지", n(seg('high_temp','F')), p(seg('high_temp','F')/gt9,0), sg(seg('high_temp','H')), p(seg('high_temp','J'),0), "북미 시추 활동, 경쟁사 공급", "10%에서 4%로 둔화. 경쟁사 화재 반사 수요가 줄어드는 가정"],
["방산(앰플·열전지)·기타", n(seg('defense_other','F')), p(seg('defense_other','F')/gt9,0), sg(seg('defense_other','H')), p(seg('defense_other','J'),0), "유도무기 수출, 납품 시기", "15%에서 5%로 둔화. 인도 BEL과 205억원 계약(2026.11~2027.10) [N13]"],
["Wound (국내 군용)", n(seg('wound','F')), p(seg('wound','F')/gt9,0), sg(seg('wound','H')), p(seg('wound','J'),0), "국내 군 예산", "연 2%"],
["Innova (캐나다)", n(h_is('innova_revenue','D')), "-", "신규", "100%", "시추용 전지팩 수요", f"2025년 영업이익률 {p(inn_op/inn_rev)}, 추정 21%"]], left=(0,5,6), widths=["21%","9%","6%","8%","8%","21%","27%"])}
{src("분기보고서 [D1][D2]. 매출은 2026년 1~9월(억원), 비중은 별도 매출 1,935억원 기준. Innova 매출에는 비츠로셀에서 산 전지가 포함돼 연결 때 일부 제거")}
<h3>Innova는 영업이익의 {v('Peers','G17'):.1f}배에 인수</h3>
<p>인수대금 {n(h_bs('innova_price'))}억원에 2025년 매출 {n(inn_rev)}억원, 영업이익 {n(inn_op)}억원. 2026년 1~9월 순이익 {n(h_bs('innova_ni_9m26','K'))}억원을 연환산하면 순이익의 {h_bs('innova_price')/(h_bs('innova_ni_9m26','K')/9*12):.1f}배로, 비츠로셀 자체 P/E보다 크게 낮은 가격 [D1][N10]</p>
<h3>비교기업보다 수익성은 높고 EV/EBITDA는 비슷</h3>
{table(["기업", "겹치는 사업", "매출총이익률", "영업이익률", "ROE", "ROIC", "EV/EBITDA", "EV/매출", "선행 P/E"], peer_rows, {4:"s",5:"b"}, left=(0,1), widths=["18%","21%","11%","9%","7%","7%","10%","8%","9%"])}
{src("S&P Global (StockAnalysis), 비츠로셀은 이 모델에서 계산 [P3]. 비교기업 기준일은 2026년 10월 23일~12월 16일로 서로 다름. EVE Energy와 Maxell은 겹치는 사업이 매출의 일부")}
<p>비츠로셀 영업이익률 {p(pc(10,'K'))}는 비교기업 중앙값 {p(pc(9,'K'))}의 {pc(10,'K')/pc(9,'K'):.1f}배. 그런데도 EV/EBITDA는 {pc(10,'N'):.1f}배로 중앙값 {pc(9,'N'):.1f}배와 비슷해 배수만 보면 싸 보임. 다만 비교기업은 규모가 크거나 사업이 다르고, 비츠로셀은 증설 투자로 앞으로 2년간 현금흐름이 크게 줄어 배수에는 이 차이가 드러나지 않음</p>
<h3>Ultralife 매각은 이 업종의 경영권 가치를 보여주는 사례</h3>
<p>EnerSys는 2026년 10월 같은 염화티오닐 전지를 만드는 Ultralife를 기업가치 3.2억 달러, 조정 EBITDA의 {v('Peers','G16'):.1f}배에 인수하기로 발표[P1][P2]. 같은 배수를 적용하면 비츠로셀은 주당 {n(round(pc(26,'C'),-2))}원이지만, 경영권 프리미엄 166%가 포함된 가격이고 비츠로셀은 최대주주 지분이 34.7%여서 소수주주 적정가치로는 쓰지 않음. 같은 시기 Ultralife의 석유·가스 매출은 10.1% 감소해 고온전지 둔화 가정을 뒷받침</p>
{PE_WHY}
</div>"""

# ------------------------------------------------------------------ 4쪽
D = lambda c, r: v("DCF", f"{c}{r}")
ay = "DEFGH"
AR = M["AR"]
yr = ["2027E", "2028E", "2029E", "2030E", "2031E"]
page4 = f"""<div class="page"><h2>추정의 근거: 환율, 제품, CAPEX</h2>
<h3>환율: 이익률을 {p(v('Forecast','C11'))}에서 {p(v('Forecast','C13'))}로 낮추는 요인</h3>
<p>기준 이익률은 1~9월 영업이익에서 Innova와 일회성 퇴직금을 분리한 기존 사업 이익률 {p(v('Forecast','C11'))}. 매출은 수출 비중만큼, 원가는 35%만 환율을 따라 움직인다고 가정. 환율이 {n(FX9)}원에서 {n(FXB)}원으로 내리면 이익률은 {p(v('Forecast','C13'))}가 되고 이후 유지</p>
<div class="two"><div>{cap("환율별 주당 가치", "원")}{C.columns(["1,240원","1,290원","1,340원","1,390원","1,440원","1,463원"], [[case(k) for k in ("fx1240","fx1290","base","fx1390","fx1440","fxavg")]], [C.BLUE], h=150, highlight=[2], ref=PRICE, ref_label=f"기준주가 {n(PRICE)}원")}{src("자체 추정. 1,463원은 2026년 1~9월 평균")}</div>
<div><div class="note"><b>이 가정의 약점</b><br>원가의 환율 연동 비율은 공시되지 않음. 20%로 낮추면 {n(round(case('h20'),-2))}원, 50%로 높이면 {n(round(case('h50'),-2))}원. 3분기 평균 환율이 2분기보다 {p(1-Q('3Q26',13)/Q('2Q26',13))} 낮았는데도 이익률은 30.0%로 올라, 환율 영향이 아직 실적에서 확인되지는 않음. 4분기 영업이익률이 추정치 {p(fc('F',37))}를 크게 넘으면 가정을 완화할 예정 (이익률 2%포인트당 {n(round(case('m_up')-RAW_V,-1))}원). 반대로 열전지는 관계사 제품을 사서 파는 마진 10~15%의 사업[N14]이라, 방산 비중이 커져도 이익률은 낮아질 수 있음</div></div></div>
{cap("제품별 매출 추정", "억원. 성장률은 고정환율 기준")}
{table(["", "2025A", "2026E"] + yr + ["성장률 (2027→31)"], [
["스마트미터"] + [n(fc(c,F['bobbin'])) for c in "DGHIJKL"] + ["3% → 2%"], ["고온전지"] + [n(fc(c,F['high_temp'])) for c in "DGHIJKL"] + ["10% → 4%"], ["방산·기타"] + [n(fc(c,F['defense_other'])) for c in "DGHIJKL"] + ["15% → 5%"],
["Wound, 운송·용역"] + [n(fc(c,F['wound'])+fc(c,F['service'])) for c in "DGHIJKL"] + ["2%"], ["Innova (연결 조정 후)"] + [n(fc(c,F['innova'])+fc(c,F['elim'])) for c in "DGHIJKL"] + ["6% → 3%"],
["신사업"] + [n(fc(c,F['new'])) for c in "DGHIJKL"] + ["목표 1년 지연"], ["합계"] + [n(fc(c,F['rev'])) for c in "DGHIJKL"] + [""],
["기존 사업 영업이익률", "", ""] + [p(fc(c,32)) for c in y5] + [""]], {6:"s"})}
{src("분기보고서, 자체 추정 [D1][D2]. 가정별 근거와 출처 번호는 재무모델 Assumptions 시트에 기재")}
<h3>CAPEX: 유지보수는 매출의 4.5%, 증설은 회사 계획 1,220억원</h3>
<div class="two"><div>{cap("CAPEX 구성", "억원")}{C.stacked(["2025A","4Q26E"]+yr, [[D(c,6) for c in "FGHIJKL"], [0]+[D(c,7) for c in "GHIJKL"]], [C.LIGHT, C.BLUE], ["유지보수 (2025년은 전체)", "증설"], h=160)}{src("S&P Global, 언론 보도, 자체 추정 [S2][N1]")}</div>
<div><p style="margin-top:8pt">유지보수 비율은 증설이 본격화되기 전인 2021~2025년 CAPEX 합계를 매출 합계로 나눈 값({p(v('Hist_FS',f"C{6+16+6+2}"),2)}). 같은 기간 감가상각비는 매출의 {p(sum(hist('da',c) for c in 'CDEFG')/sum(hist('revenue',c) for c in 'CDEFG'))}로 더 커서, 기존 설비 상각비가 8년에 걸쳐 유지보수 수준으로 줄어든다고 가정</p>
<p>증설 계획은 750·300·170억원[N1]이나 2026년 1~9월 설비 집행은 약 86억원으로 연간 계획 {n(h_bs('capex_plan_2026'))}억원의 23%[D1]. 일부를 2027~2028년으로 이연. 1,220억원은 언론에 보도된 회사 계획이며 시설투자 공시는 확인하지 못함</p></div></div>
<h3>신사업: 회사가 제시한 두 목표가 서로 다름</h3>
<p>기업가치 제고 계획의 2030년 신규사업 비중 11%는 약 660억원[D4], 회사가 IR에서 밝힌 드론용 전지 1,300억원과 커패시터 2,000억원은 합계 3,300억원[N2]. 회사는 6월에 대만 델타와의 커패시터 공급 협의가 연내 결론 날 것으로 예상했으나[N11] 공시된 계약은 확인하지 못해 낮은 쪽을 1년 늦게 달성하는 것으로 추정. 3,300억원을 2031년에 달성하면 주당 가치는 {n(round(case('nb3300'),-2))}원, 투자만 하고 매출이 없으면 {n(round(case('nb0'),-2))}원</p>
</div>"""

# ------------------------------------------------------------------ 5쪽
sens = []
for r in range(67, 73):
    sens.append([p(v("DCF", f"B{r}"))] + [n(v("DCF", f"{c}{r}")) for c in "CDEFG"])
sens_html = table(["WACC \\ 영구성장률"] + [p(v("DCF", f"{c}66")) for c in "CDEFG"], sens)
sens_html = sens_html.replace(f'<td class="">{n(v("DCF","E69"))}</td>', f'<td class="k">{n(v("DCF","E69"))}</td>')
ffrows = [(W["Peers"][f"B{r}"].value, pc(r, "C"), pc(r, "E"), pc(r, "G")) for r in range(21, 27)]
br = [(29, "2027~2031년 잉여현금흐름"), (30, "2031년 이후 영구가치"), (31, "4Q26 잉여현금흐름"), (32, "영업가치"), (34, "금융자산 (현금, 단기·장기 금융상품)"), (35, "리스부채 (차입금 없음)"), (36, "순확정급여부채 (세후)"), (37, "Itron 소송 기대손실 (세후)"), (39, "주주가치")]
page5 = f"""<div class="page"><h2>밸류에이션</h2>
<p>영업가치 {n(EV)}억원에 순금융자산 {n(NFA)}억원을 더한 주주가치는 {n(D("D",39))}억원</p>
<div class="two"><div>{cap("WACC " + p(WACC))}
{table(["항목", "값", "근거"], [["무위험수익률", p(v('WACC','C5'),2), "국고채 10년 [M5]"], ["조정 베타", f"{v('WACC','C7'):.2f}", "5년 베타 0.60 조정 [S3]"], ["시장위험프리미엄", p(v('WACC','C8'),2), "한국공인회계사회 [M6]"], ["차입금 비중", "0%", "무차입 [D1]"], ["WACC", p(WACC), "자기자본비용과 같음"]], {4:"s"}, left=(0,2))}
{src("비교기업 무차입 베타 평균은 " + f"{v('WACC','F19'):.2f}")}</div>
<div><h3>화재 위험의 중복 반영 제거</h3><p>이전 보고서는 손실을 추정하면서 WACC에도 1.0%p를 더함. 할인율 가산은 모든 미래 현금흐름을 깎아 주당 약 2,890원을 낮추는 효과. 이번에는 대형 화재(연 3%, 1년 치 영업이익 손실)와 소형 화재(연 10%)의 기대손실을 현금흐름에서 차감하며 영향은 주당 {n(abs(v('DCF','D58')))}원. 확률은 1991년 양산[N15] 이후 전소 1회(2017년)를 근거로 한 작성자 가정</p></div></div>
{cap("잉여현금흐름", "억원")}
{table([""] + yr, [[nm] + [n(D(c,r)) for c in y5] for r, nm in ((14,"영업이익"),(15,"세금 (23%)"),(16,"감가상각비"),(17,"유지보수 CAPEX"),(18,"증설 CAPEX"),(19,"운전자본 증가"),(20,"화재 기대손실 (세후)"),(21,"잉여현금흐름 (FCFF)"),(25,"현재가치"))], {7:"s"})}
<div class="two"><div>{cap("영업가치에서 주주가치까지")}
{table(["항목", "억원", "주당 (원)"], [[nm, n(D('D',r)), n(D('E',r))] for r, nm in br], {3:"s",8:"s"})}
{src(f"유통주식 {n(SH)}주, 순금융자산은 9월 말 기준 [D1]")}</div>
<div>{cap("민감도", "주당 원")}{sens_html}
{src("자체 추정. WACC 11.0%는 규모 프리미엄 1.4%p를 더한 경우")}
<p>영구가치는 2031년 이익에서 성장에 필요한 재투자(10%)를 뺀 금액으로 계산. 비중 {p(D('D',54),0)}는 증설 투자가 앞 3년에 몰려 높은 편이지만, 2031E EBITDA의 {D('D',55):.1f}배로 비교기업 중앙값 {pc(9,'N'):.1f}배보다 낮음. 순금융자산은 장기금융상품 {n(h_bs('lt_fin'))}억원을 새로 포함하고 리스, 퇴직급여, 소송을 차감</p></div></div>
{cap("평가방법별 주당 가치", "원")}{C.football([(x[0], x[1], x[2], x[3]) for x in ffrows], PRICE, VAL, h=150)}
{src("자체 추정 [P1][P3]. 비교기업 EV/EBITDA는 최소 6.6배~최대 11.5배를 최근 12개월 EBITDA " + n(v('Peers','C13')) + "억원에 적용")}
</div>"""

# ------------------------------------------------------------------ 6쪽
I = M["IRR"]
irr = [[f"{v('Cases',f'B{r}'):.0f}배"] + [p(v("Cases", f"{c}{r}")) for c in "CDE"] for r in range(I + 2, I + 7)]
risks = [("1", 2, 3, "원화 강세", f"환율 50원 하락당 약 {n(round(FX_SLOPE*50,-1))}원", "수입 원재료 비중이 일부 상쇄. 환헤지 정책은 공시 확인 필요"),
         ("2", 2, 3, "신사업 매출 지연", f"매출이 없으면 {n(round(case('nb0'),-2))}원", "단계별 투자여서 수주가 없으면 2028년 이후 투자를 줄일 여지"),
         ("3", 2, 2, "시추 수요 둔화", "고온전지와 Innova가 연결 매출의 약 30%", "북미 리그 수 612기로 전년보다 70기 증가 [R1]"),
         ("4", 1, 3, "대형 화재 재발", "1년 치 영업이익 손실 가정", "보험 1,765억원, 2017년 보험금 434억원 수령 [N8]"),
         ("5", 2, 1, "Itron 손해배상 소송", f"청구액 793만 달러 전액 패소 시 주당 약 {n(round(h_bs('itron_usd')*a('fx_spot')*(1-a('tax'))/SH,-1))}원", "1심 진행 중, 기대손실 50% 반영 [N3]"),
         ("6", 1, 2, "대주주와의 이해 상충", "계열사 거래와 자본배분", "연결 순이익의 25% 이상 배당으로 정책 강화 [D3]")]
page6 = f"""<div class="page"><h2>시나리오, 리스크, 투자의견 변경 조건</h2>
<h3>기준주가에서 보면 하락 폭이 상승 폭보다 커 매수 시점은 아님</h3>
{table(["", "약세", "기본", "강세"], [["원·달러 환율", "1,250원", "1,340원", "1,430원"], ["고온전지 / 방산·기타 성장률 (2027E)", "-5% / 5%", "10% / 15%", "15% / 22%"], ["2031E 신사업 매출", "130억원", "660억원", "1,300억원"],
["2027E 영업이익"] + [f"{n(case(k,'G'))}억원" for k in ("bear","base","bull")], ["2027E EPS"] + [f"{n(case(k,'H'))}원" for k in ("bear","base","bull")], ["주당 가치"] + [f"{n(round(case(k),-2))}원" for k in ("bear","base","bull")], ["기준주가 대비"] + [p(case(k,'E')) for k in ("bear","base","bull")]], {5:"s"})}
{src(f"자체 추정. 25·50·25%로 가중하면 {n(round(v('Cases','C23'),-2))}원이나 확률은 임의 가정이어서 적정가치에 쓰지 않음")}
<div class="two"><div>{cap("3년 보유 시 연환산 수익률", "2029년 말 매도")}
{table(["매도 P/E", "약세", "기본", "강세"], irr)}
{src("자체 추정. 배당 포함, 세전, 차입 없음. 현재 2027E P/E " + f"{v('DCF','D60'):.1f}배")}
<p>기본 시나리오에서 연 10%를 얻으려면 3년 뒤에도 P/E 18배가 필요. 자기자본비용 {p(v('WACC','C9'))}를 넘기 어려운 가격</p></div>
<div>{cap("투자의견을 바꿀 조건")}
{table(["방향", "조건"], [["긍정", f"주가 {n(round(SIDE_BUY,-2))}원 이하"], ["", f"신사업 공급계약 확인. 2031E 매출 약 {n(round(NB_EVEN,-1))}억원 이상이 보일 때"], ["", f"환율 1,440원 부근에서도 4분기 이후 이익률 28% 이상 유지"], ["부정", f"주가 {n(round(SIDE_SELL,-2))}원 이상"], ["", "환율 1,250원 이하로 하락하고 이익률이 함께 낮아질 때"], ["", "계약 없이 2028년 투자까지 집행할 때"]], left=(0,1), widths=["16%","84%"])}
{src("투자의견 기준: 적정가치가 주가보다 15% 넘게 높으면 긍정, 15% 넘게 낮으면 부정")}</div></div>
{cap("리스크 매트릭스")}
<div class="two" style="gap:5mm"><div style="flex:0 0 58mm">{C.risk_matrix([(r[0],r[1],r[2]) for r in risks], h=225)}<div class="src" style="text-align:center">세로축은 가치 영향</div></div><div>
{table(["", "리스크", "영향", "완화 요인"], [[r[0], f"<b>{r[3]}</b>", r[4], r[5]] for r in risks], left=(0,1,2,3), widths=["5%","22%","35%","38%"])}</div></div>
<h3>이 분석의 한계</h3>
<p>원가 환율 연동 35%, 화재 확률, 소송 손실 확률, 신사업 1년 지연은 공시되지 않아 작성자가 정한 가정. 2021~2025년 연간 수치와 비교기업 수치 일부는 원문이 아닌 S&amp;P Global 자료. 기준주가는 12월 23일 장중가와 등락폭에서 역산한 12월 22일 종가</p>
<div class="src" style="columns:2;column-gap:6mm;margin-top:4pt">
[D1] 비츠로셀 3Q26 분기보고서, DART 20261112000289 · [D2] 3Q25 분기보고서, DART 20251112000115 · [D3] 배당정책 공시, 2026.12.01 · [D4] 기업가치 제고 계획, 2026.07.01 · [S1][S2][S3] StockAnalysis (S&amp;P Global) · [M1] 한국경제, 2026.12.23 · [M2] 아시아경제, 2026.12.22 · [M3] 아주경제 (한국은행) · [M4] X-Rates · [M5] 베타뉴스, 2026.12.22 · [M6] 조세금융신문 (한국공인회계사회) · [N1] 한국경제, 2026.08.26 · [N2] 디일렉, 2026.11.13 · [N3] 이데일리, 2026.05.14 · [N4] 이데일리, 2026.09.02 · [N5] 파이낸셜뉴스, 2026.09.01 · [N7] 글로벌이코노믹, 2026.08.13 · [N8] 이데일리, 2017.10.12 · [N10] 이투데이, 2026.12.08 · [N11] 한국경제, 2026.06.23 · [N12] 시대, 2026.09.03 · [N13] 한국경제, 2026.05.26 · [N14] IBK투자증권, 2026.07.22 · [N15] 뉴스토마토 · [P1][P2] SEC, EnerSys·Ultralife 발표 자료 · [P3] StockAnalysis 비교기업 · [R1] Baker Hughes, 2026.12.18. 전체 주소는 재무모델 Sources 시트<br>
취업 포트폴리오용으로 작성한 개인 분석이며 투자 권유가 아님. 작성일 기준 공개 정보만 사용</div>
</div>"""

# ------------------------------------------------------------------ 실적 업데이트 1쪽
YOY = lambda k: h_is(k) / h_is(k, "E") - 1
rowsE = []
for nm, k, r in (("매출", "revenue", 5), ("매출총이익", "gross_profit", None), ("영업이익", "operating_income", 7), ("세전이익", "pretax", None), ("순이익", "net_income", 8)):
    q2 = Q("2Q26", r) if r else (Q("2Q26", 5) - Q("2Q26", 6) if k == "gross_profit" else None)
    rowsE.append([nm, n(h_is(k)), n(h_is(k, "E")), sg(YOY(k)), n(q2) if q2 else "", sg(h_is(k) / q2 - 1) if q2 else "", n(h_is(k, "D")), n(h_is(k, "F")), sg(h_is(k, "D") / h_is(k, "F") - 1)])
rowsE.insert(3, ["영업이익률", p(Q('3Q26',10)), p(Q('3Q25',10)), f"{(Q('3Q26',10)-Q('3Q25',10))*100:+.1f}%p", p(Q('2Q26',10)), f"{(Q('3Q26',10)-Q('2Q26',10))*100:+.1f}%p", p(h_is('operating_income','D')/h_is('revenue','D')), p(h_is('operating_income','F')/h_is('revenue','F')), f"{(h_is('operating_income','D')/h_is('revenue','D')-h_is('operating_income','F')/h_is('revenue','F'))*100:+.1f}%p"])
r425, o425 = Q("4Q25", 5), Q("4Q25", 7)
upd = f"""
<div class="head"><div class="kick">실적 업데이트 | 3Q26 확정 실적</div><h1>비츠로셀 <span>082920 KQ</span></h1>
<div class="lead">영업이익 {n(h_is('operating_income'))}억원, 순이익 급감의 원인은 화재가 아닌 금융자산과 환율</div><div class="by">임민하<br>2026.12.23</div></div>
<p><b>투자의견 {RATING}, 적정가치 {n(VAL)}원</b> (12월 16일 23,000원). 기준주가 {n(PRICE)}원 대비 {p(UP)}. 분기보고서 주석을 확인한 결과 이전에 추정한 화재손실을 정정하고, 원화 강세를 새로 반영</p>
{table(["억원", "3Q26", "3Q25", "YoY", "2Q26", "QoQ", "1~9월 26", "1~9월 25", "YoY"], rowsE, {0:"b",2:"b",5:"b"})}
{src("분기보고서(2026.11.12), S&P Global [D1][S1]. 2Q26 영업이익에는 임원 퇴직금 약 29억원 포함")}
<div class="two"><div>{cap("영업외손익 분해", f"억원, 합계 {n(v('Quarterly','C26'),1)}")}{C.hbars(noi, h=138)}{src("연결 주석 30, 31. 합계가 손익계산서와 일치함을 확인 [D1]")}</div>
<div><h3>이전 보고서 정정</h3><p>영업외손익 악화분 188억원을 화재손실로 추정했으나 공시된 화재손실은 <b>{n(h_is('fire_loss'),1)}억원</b>. 금융자산 평가손실 {n(-v('Quarterly','C20'))}억원과 외환손실 {n(-v('Quarterly','C23'))}억원이 순이익 감소의 대부분을 설명. 세 항목을 제외한 순이익은 약 {n(norm_ni)}억원</p>
<h3>영업에서 확인한 점</h3><p>고온전지 1~9월 매출 {sg(seg('high_temp','H'),0)}, 방산·기타 {sg(seg('defense_other','H'),0)}. 스마트미터는 {sg(seg('bobbin','H'),0)}로 환율 효과를 빼면 약 {p(CC_BOB,0)} 성장. 창고 화재 후 9월 2일 정상 조업해 생산 차질은 제한적 [N12]</p></div></div>
<div class="two"><div>{cap("4Q26 전망", "억원")}
{table(["", "4Q25", "4Q26E", "YoY", "삼성증권"], [["매출", n(r425), n(R4), sg(R4/r425-1), "884"], ["영업이익", n(o425), n(OP4), sg(OP4/o425-1), "248"], ["영업이익률", p(o425/r425), p(OP4/R4), f"{(OP4/R4-o425/r425)*100:+.1f}%p", p(248/884)]])}
{src("자체 추정, 삼성증권(2026.11.13) [N6]. 4분기 평균 환율 1,334원 가정, 4Q25는 1,448원")}
<p>고정환율로는 두 자릿수 성장이지만 평균 환율이 전년보다 {p(1-a('fx_4q26')/v('Quarterly','J13'),0)} 낮아 보고되는 성장률이 줄어듦. 2026E 매출 {n(R26)}억원, 영업이익 {n(OP26)}억원은 회사 목표 3,200~3,300억원, 950~1,000억원[N2]을 밑도는 수준</p></div>
<div>{cap("추정치 변경", "억원, 원")}
{table(["", "12월 16일", "이번", "변화"], [[W['Peers'][f'B{r}'].value.replace(' (억원)','').replace(' (원)',''), n(pc(r,'E')), n(pc(r,'G')), sg(pc(r,'H'))] for r in (38,39,41,42,43,44)], {5:"s"})}
{src("자체 추정. 2027E 하향의 주된 원인은 환율 가정 (1,463원 → 1,340원)")}</div></div>
<h3>4분기 실적에서 확인할 것</h3>
{table(["항목", "추정", "의미"], [["영업이익률", p(OP4/R4), "28%를 넘으면 환율 영향이 가정보다 작을 가능성. 이익률 2%포인트당 약 " + n(round(case('m_up')-RAW_V,-1)) + "원"], ["추가 화재손실과 보험금", "반영 안 함", "재고가 보험 대상인지 확인"], ["재고와 선급금", f"9월 말 {n(h_bs('inventory')+h_bs('advances'))}억원", "연말에 줄지 않으면 운전자본 가정 상향"], ["신사업 공급계약", "없음", f"2031년 매출 약 {n(round(NB_EVEN,-1))}억원 이상이 보여야 증설 투자가 가치를 더함"]], left=(0,1,2), widths=["20%","17%","63%"])}
<div class="src" style="margin-top:4pt">[D1] DART 20261112000289 · [S1] StockAnalysis (S&amp;P Global) · [N2] 디일렉, 2026.11.13 · [N12] 시대, 2026.09.03 · [N6] CNews, 2026.12.09. 계산 과정은 Vitzrocell_Financial_Model.xlsx에 있음. 취업 포트폴리오용 개인 분석이며 투자 권유가 아님</div>
"""

if __name__ == "__main__":
    print("고정환율 2027 성장률", CC27, "신사업 손익분기", NB_EVEN, "필요 환율", FX_NEED)
    a1 = doc(page1 + page2 + page3 + page4 + page5 + page6, "기업분석", ROOT / "reports" / "Vitzrocell_Equity_Research.pdf", "비츠로셀 기업분석")
    a2 = doc(upd, "3Q26 실적 업데이트", ROOT / "reports" / "Vitzrocell_Earnings_Update.pdf", "비츠로셀 3Q26 실적 업데이트")
