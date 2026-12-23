"""재무모델의 계산 결과를 읽어 PDF 보고서 두 개를 만든다. 본문과 표의 숫자는 모델 셀에서 가져온다."""
from __future__ import annotations
import json
import re
from pathlib import Path
import openpyxl
from openpyxl.utils import get_column_letter as L
from weasyprint import HTML
import charts as C

ROOT = Path(__file__).resolve().parents[1]
W = openpyxl.load_workbook(ROOT / "model" / "Vitzrocell_Financial_Model.xlsx", data_only=True)
M = json.loads((ROOT / "model" / "cell_map.json").read_text(encoding="utf-8"))


def v(sheet, ref):
    x = W[sheet][ref].value
    assert x is not None, f"{sheet}!{ref} 비어 있음"
    return x


# 모델 접근 함수. j: 0=1~9월, 1=4Q26, 2=2026, 3~7=2027~2031. 과거 연도는 "E"(2024), "F"(2025)
X = lambda s, k, j=0, c="base": v(s, f"{j if isinstance(j, str) else L(M['W0'] + M['CASES'][c] * M['WB'] + j)}{M['SPEC'][s][k]}")
cs = lambda k, col="K": v("Cases", f"{col}{M['CR'][k]}")
by = lambda k: v("Base_Year", M["B"][k])
gb = lambda g, col: v("Base_Year", f"{col}{M['GB'][g]}")
am = lambda k: v("Assumptions", M["CM"][k])
hs = lambda k, col="C": v("Hist", f"{col}{M['H'][k]}")
raw = lambda t, k, c="value": v("Raw_Data", M["RAW"][f"{t}|{k}|{c}"])
ex = lambda k: raw("external", k)
osn = lambda k: v("Cases", M["OS"][k])
imp = lambda k: v("Cases", M["IM"][k])
wa = lambda k: v("WACC", f"C{M['WR'][k]}")
n = lambda x, d=0: "-" if round(x, d) == 0 else f"{x:,.{d}f}" if x > 0 else f"({abs(x):,.{d}f})"
p = lambda x, d=1: f"{x * 100:.{d}f}%" if x >= 0 else f"-{abs(x) * 100:.{d}f}%"
sg = lambda x, d=1: f"{x * 100:+.{d}f}%"
h2 = lambda x: n(round(x, -2))
ten = lambda x: n(round(x, -1))

VAL, UP, PRICE, RATING = v("Summary", "C5"), v("Summary", "C6"), v("Summary", "C7"), v("Summary", "C8")
BEAR, BULL = v("Summary", "I5"), v("Summary", "I6")
assert v("Summary", "C11") == "모두 통과", "모델 검증을 먼저 확인"
WACC = wa("wacc")
FY = range(2, 8)
FX9, FX27, SPOT = by("fx9"), X("Revenue", "p_fx"), raw("fx", "usd_spot")
NFA = X("DCF", "nf")
EVEN, NBASE = v("NewBiz", "C31"), v("NewBiz", "C32")
BUY, SELL = round(VAL / 1.15, -2), round(VAL / .85, -2)
PLAN = am("exp_plan")
UM = p(am("umat"), 0)
GR_ = f"{n(ex('guide_rev_lo'))}~{n(ex('guide_rev_hi'))}억원"
GO_ = f"{n(ex('guide_op_lo'))}~{n(ex('guide_op_hi'))}억원"
YR = ["2024A", "2025A", "2026E", "2027E", "2028E", "2029E", "2030E", "2031E"]
R9G = hs("i_revenue", "H")

CSS = """
@page { size: A4; margin: 15mm 16mm 15mm 16mm;
  @bottom-left { content: "비츠로셀 (082920) FOOT"; font: 7pt 'Noto Sans CJK KR'; color: #5d6875; }
  @bottom-right { content: counter(page); font: 7pt 'Noto Sans CJK KR'; color: #5d6875; } }
* { box-sizing: border-box; }
body { font: 9pt/1.62 'Noto Sans CJK KR'; color: #1d2733; margin: 0; }
i { font-style: normal; white-space: nowrap; } a { color: #17365d; text-decoration: none; font-size: .86em; }
.top { display: flex; justify-content: space-between; font-size: 8pt; color: #5d6875; border-bottom: 1.6pt solid #17365d; padding-bottom: 3pt; }
h1 { font-size: 19pt; margin: 8pt 0 0; line-height: 1.25; } h1 span { font-size: 10pt; font-weight: 400; color: #5d6875; }
.lead { font-size: 12.5pt; font-weight: 700; color: #17365d; margin: 3pt 0 9pt; line-height: 1.45; }
h2 { font-size: 13pt; color: #17365d; margin: 0 0 7pt; padding-bottom: 3pt; border-bottom: 1pt solid #17365d; }
h3 { font-size: 10.2pt; margin: 9pt 0 2pt; line-height: 1.45; } h3:first-child { margin-top: 0; }
p { margin: 0 0 5pt; }
table { width: 100%; border-collapse: collapse; font-size: 7.9pt; line-height: 1.42; margin: 2pt 0; }
th { font-weight: 700; padding: 2.6pt 3.5pt; text-align: right; border-top: 1pt solid #17365d; border-bottom: .7pt solid #17365d; vertical-align: bottom; }
td { padding: 2.4pt 3.5pt; text-align: right; border-bottom: .4pt solid #dfe4ea; vertical-align: top; }
th:first-child, td:first-child, .l { text-align: left !important; }
tr:last-child td { border-bottom: 1pt solid #17365d; } tr.b td { font-weight: 700; } tr.s td { font-weight: 700; border-top: .7pt solid #17365d; }
td.e, th.e { border-left: .7pt solid #8a94a3; } td.k { font-weight: 700; text-decoration: underline; }
.src { font-size: 6.8pt; color: #5d6875; line-height: 1.45; margin: 2pt 0 7pt; } .src a { font-size: 1em; }
.cap { font-size: 8.6pt; font-weight: 700; margin: 6pt 0 3pt; } .cap span { font-weight: 400; color: #5d6875; font-size: 7.5pt; }
.two { display: flex; gap: 7mm; } .two > div { flex: 1; min-width: 0; }
.page { break-before: page; } .side { flex: 0 0 52mm !important; } .side td { padding: 3pt 0; } .side tr:first-child td { border-top: 1pt solid #17365d; }
"""


def table(head, rows, cls=None, left=(0,), widths=None, est=None):
    """est: 추정 구간이 시작되는 열 번호(세로선 표시)."""
    cls = cls or {}
    c = lambda i: " ".join(x for x in ("l" if i in left else "", "e" if i == est else "") if x)
    th = "".join(f'<th class="{c(i)}"{f" style=width:{widths[i]}" if widths else ""}>{x}</th>' for i, x in enumerate(head or []))
    tr = "".join(f'<tr class="{cls.get(j, "")}">' + "".join(f'<td class="{c(i)}">{x}</td>' for i, x in enumerate(r)) + "</tr>" for j, r in enumerate(rows))
    return f"<table>{'<tr>' + th + '</tr>' if head else ''}{tr}</table>"


cap = lambda t, u="": f'<div class="cap">{t} <span>{u}</span></div>'
src = lambda s: f'<div class="src">자료: {s}</div>'
SRC = {r[0]: r for r in W["Sources"].iter_rows(min_row=5, min_col=2, max_col=8, values_only=True) if r[0]}
USED = {}


def link(html, doc_id):
    def f(m):
        USED.setdefault(doc_id, set()).add(m[1])
        return f'<a href="{SRC[m[1]][5]}">[{m[1]}]</a>'
    return re.sub(r"\[([DSMNPRK]\d+)\]", f, html)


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
    assert "·" not in re.sub(r"<[^>]+>", "", body), "중간점 사용"
    html = f'<html lang="ko"><head><meta charset="utf-8"><title>{title}</title><meta name="author" content="임민하"><style>{CSS.replace("FOOT", foot)}</style></head><body>{keep_words(link(body, title))}</body></html>'
    out.parent.mkdir(exist_ok=True)
    d = HTML(string=html).render()
    d.write_pdf(out)
    print(out.name, len(d.pages), "쪽")


row = lambda lab, s, k, f, js=("E", "F", *FY): [lab] + [f(X(s, k, j)) for j in js]
g27 = X("Revenue", "ccy", 3)
q_ = lambda k, i: v("Hist", f"{L(13 - 10 + i)}{M['H'][k]}")  # i: 0=1Q24 ... 10=3Q26
QL = ["1Q25", "2Q25", "3Q25", "4Q25", "1Q26", "2Q26", "3Q26"]
irr = lambda m, c: v("Cases", f"{c}{M['IRR'][str(m)]}")

# ------------------------------------------------------------------ 1. 투자 판단과 실적 전망
OPX = [v("Estimates", f"C{r}") for r in range(52, 58)]
page1 = f"""
<div class="top"><span>기업분석, 일차전지와 방산 소재부품</span><span>2026년 12월 23일, 임민하</span></div>
<h1>비츠로셀 <span>082920 KQ</span></h1>
<div class="lead">본업은 성장하지만 2027년 이익은 환율에 막힘, 투자의견 {RATING}</div>
<div class="two"><div>
<p>적정가치 {n(VAL)}원은 기준주가 {n(PRICE)}원보다 {p(-UP)} 낮다. 주가는 2027년 예상 이익의 {v('Comps','C30'):.1f}배로, 원달러 환율이 {ten(imp('fxneed'))}원까지 오르거나 기존 사업 이익률이 {imp('mneed')*100:.1f}%포인트 높아져야 설명되는 가격이다.</p>
<h3>1. 물량은 늘지만 환율이 증가분을 상쇄한다</h3>
<p>2027년 매출은 환율을 고정하면 {p(g27)} 늘지만, 원달러가 2026년 평균 {n(X('Revenue','usd',2))}원에서 {n(FX27)}원으로 내려가 보고 기준으로는 {p(X('Revenue','yoy',3))} 증가에 그친다. 영업이익은 {n(X('Costs','ebit',2))}억원에서 {n(X('Costs','ebit',3))}억원으로 줄 전망이다. 회사는 환위험을 줄이는 파생상품을 쓰지 않아 환율 50원마다 적정가치가 약 {ten(imp('fx50'))}원 움직인다. [D1]</p>
<h3>2. {n(PLAN)}억원 증설은 매출 {ten(EVEN)}억원을 넘어야 가치를 더한다</h3>
<p>드론용 전지와 커패시터 매출이 2031년 {ten(EVEN)}억원에 이르러야 투자하지 않은 경우와 가치가 같다. 회사 공시 목표에서 도출한 기본 추정 {n(NBASE)}억원으로는 부족하고, IR에서 제시한 목표 {n(v('NewBiz','C33'))}억원의 {p(v('NewBiz','C34'),0)}에 해당한다. 확정된 공급계약은 아직 확인되지 않는다. [D4][N1][N2]</p>
<h3>3. 재무구조와 배당은 튼튼하나 매수 근거로는 부족하다</h3>
<p>순금융자산 {n(NFA)}억원은 시가총액의 {p(NFA/v('Comps','G11'),0)}다. 배당도 연결 순이익의 25% 이상으로 늘었다. 그래도 기준주가에 사서 3년 뒤 P/E 15배에 팔면 연 수익률은 {p(irr(15,'F'))}로 자기자본비용 {p(WACC)}에 못 미친다. 주가가 {n(BUY)}원 이하로 내려가거나 신사업 계약이 확인되면 의견을 높인다. [D3]</p>
</div><div class="side">{table(None, [["투자의견", f"<b>{RATING}</b>"], ["적정가치", f"<b>{n(VAL)}원</b>"], ["기준주가 (12월 22일)", f"{n(PRICE)}원"], ["기준주가 대비", p(UP)], ["약세 / 강세", f"{n(BEAR)} / {n(BULL)}원"], ["시가총액", f"{n(v('Comps','G11'))}억원"], ["순금융자산", f"{n(NFA)}억원"], ["P/E, 2027E", f"{v('Comps','C30'):.1f}배"], ["EV/EBITDA, 2027E", f"{v('Comps','C31'):.1f}배"], ["ROE, 2026E", p(X('Costs','roe',2))],
["52주 최고 / 최저", f"{n(ex('hi52'))} / {n(ex('lo52'))}원"], ["최대주주 (비츠로테크)", p(ex('holder'))], ["유통주식", f"{n(X('DCF','ns'))}만주"]])}
{src("한국경제, 분기보고서, 자체 추정 [M1][D1]. 유통주식은 발행주식에서 자기주식을 뺀 수")}</div></div>
{cap("2027년 영업이익 변화 요인", "억원")}{C.waterfall([("2026E", OPX[0], "total"), ("일회성 퇴직금", OPX[1], "delta"), ("물량과 인건비 등", OPX[2], "delta"), ("환율", OPX[3], "delta"), ("상각과 준비비용", OPX[4], "delta"), ("2027E", OPX[5], "total")], h=150)}
{src("자체 추정. 환율 효과는 모델에서 환율만 바꿔 다시 계산한 값")}
{cap("실적과 전망", "억원, 원, 배")}
{table([""] + YR, [row("매출", "Costs", "rev", n), row("증가율", "Revenue", "yoy", p), row("영업이익", "Costs", "ebit", n), row("영업이익률", "Costs", "opm", p), row("순이익", "Costs", "ni", n), row("EPS", "Costs", "eps", n), ["P/E"] + [f"{PRICE / X('Costs','eps',j):.1f}" for j in ("E", "F", *FY)], ["잉여현금흐름", n(hs("fcf", "F")), n(hs("fcf", "G")), ""] + [n(X("DCF", "fcff", j)) for j in range(3, 8)]], {0: "b", 2: "b", 5: "b"}, est=3)}
{src("S&P Global, 자체 추정 [S1][S2]. EPS는 현재 유통주식 수 기준. 잉여현금흐름은 실적이 영업현금흐름에서 CAPEX를 뺀 값, 추정이 FCFF")}
"""

# ------------------------------------------------------------------ 2. 사업 구조와 산업
gt = v("Base_Year", f"E{M['GT']}")
sh_ = lambda *g: p(sum(gb(x, "E") for x in g) / gt, 0)
usd = lambda g: p(gb(g, "G"), 0)
dfx = lambda *g: p(sum(gb(x, "E") * gb(x, "G") for x in g) / sum(gb(x, "E") for x in g), 0)
page2 = f"""<div class="page"><h2>사업 구조와 산업</h2>
<h3>교체가 어려운 곳에 들어가는 전지, 공급사가 쉽게 바뀌지 않는 시장</h3>
<p>주력인 염화티오닐 일차전지는 자가방전이 적어 10년 넘게 쓸 수 있다. 계량기, 시추 장비, 유도무기처럼 교체 비용과 고장 비용이 큰 곳에 쓰여 고객은 공장 실사와 장기 인증을 거쳐 공급사를 정한다. 한 번 채택되면 매출이 오래 이어지지만, 신규 수요는 고객사의 교체 일정과 예산에 좌우된다.</p>
{table(["사업", "1~9월 매출", "비중", "달러 비중", "수요를 움직이는 요인", "성장률 근거와 2027E 가정"], [
["스마트미터 (Bobbin)", n(gb('bobbin','E')), sh_('bobbin'), usd('bobbin'), "유럽과 북미의 계량기 교체 주기", f"1~9월 고정환율 성장 {p(by('cc_bobbin'))}, 시장 전망 {ex('mkt_smart_lo')*100:.0f}~{ex('mkt_smart_hi')*100:.0f}%. 가정 {p(X('Revenue','g_bobbin',3),0)}"],
["고온전지", n(gb('high_temp','E')), sh_('high_temp'), usd('high_temp'), "북미 시추 활동, 경쟁사 공급 차질", f"1~9월 고정환율 성장 {p(by('cc_high'),0)}, 시장 전망 {ex('mkt_high_lo')*100:.0f}~{ex('mkt_high_hi')*100:.0f}%. 가정 {p(X('Revenue','g_high_temp',3),0)}"],
["앰플전지, 열전지", n(gb('ampoule','E') + gb('thermal','E')), sh_('ampoule', 'thermal'), dfx('ampoule', 'thermal'), "포탄 신관과 유도무기 수출, 납품 시기", f"인도 BEL 계약 {ex('bel_usd'):.1f}백만 달러, 관계사 열전지 증설. 가정 {p(X('Revenue','g_ampoule',3),0)}와 {p(X('Revenue','g_thermal',3),0)}"],
["Wound (국내 군용)", n(gb('wound','E')), sh_('wound'), "1% 미만", "국내 군 조달 예산", f"예산 증가율 수준. 가정 {p(X('Revenue','g_wound',3),0)}"],
["EDLC, CR, 운송 등", n(gb('other','E') + gb('service','E')), sh_('other', 'service'), dfx('other', 'service'), "계량기 보조전원, 산업용", f"가정 {p(X('Revenue','g_other',3),0)}와 {p(X('Revenue','g_service',3),0)}"],
["별도 합계", n(gt), "100%", p(v('Base_Year', f"G{M['GT']}"), 0), "", ""],
["Innova (캐나다)", n(by('inn9')), "", "캐나다달러", "시추용 전지팩 수요", f"캐나다달러 기준 가정 {p(X('Revenue','g_inn',3),0)}"]], {5: "s"}, left=(0, 4, 5), widths=["17%", "10%", "7%", "10%", "23%", "33%"])}
{src("분기보고서, 한국IR협의회, 한국경제, IBK투자증권 [D1][D2][K1][N13][N14]. 매출은 억원. 달러 비중은 공시된 수출 비중에 수출 중 달러 거래 90%를 곱한 값. 가정은 작성자")}
<div class="two"><div>{cap("실제 성장률과 시장 전망", "고정환율, 1~9월 전년 대비")}
{C.columns(["스마트미터", "고온전지"], [[by('cc_bobbin'), by('cc_high')], [(ex('mkt_smart_lo') + ex('mkt_smart_hi')) / 2, (ex('mkt_high_lo') + ex('mkt_high_hi')) / 2]], [C.BLUE, C.LIGHT], ["비츠로셀", "시장 전망 중간값"], fmt=C.p1, h=140)}{src("분기보고서, 한국IR협의회, 자체 계산 [D1][D2][K1]. 시장 전망은 연평균")}</div>
<div>{cap("자체 생산품과 매입 상품의 매출총이익률", "2026년 1~9월")}
{C.columns(["자체 생산품", "매입 상품 (열전지 등)"], [[by('gm_prod'), by('gm_goods')]], [C.BLUE], fmt=C.p1, h=140)}{src("분기보고서 연결 주석 27과 29에서 계산 [D1]")}</div></div>
<h3>방산 매출이 늘어도 이익 기여는 제품마다 다르다</h3>
<p>유도무기용 열전지는 관계사 비츠로밀텍이 만들고 비츠로셀은 사서 판다. 공시된 상품매출과 상품원가로 계산한 이익률은 {p(by('gm_goods'))}로 자체 생산품 {p(by('gm_prod'))}의 3분의 1에도 못 미친다. 2027년 7월 관계사의 생산능력이 두 배가 되면[N14] 열전지 매출은 빠르게 늘겠지만 이익 기여는 작다. 반대로 앰플전지는 직접 생산해 인도 수주가 이익으로 이어지는 폭이 크다.</p>
<h3>고온전지는 셀에서 팩으로 넓혔고, 인수 가격이 낮았다</h3>
<p>2025년 10월 캐나다 Innova를 {n(v('Comps','F20'))}억원에 인수해 시추용 전지팩까지 공급한다. 인수가는 2025년 영업이익의 {v('Comps','H20'):.1f}배로 비츠로셀 자신의 배수보다 낮다. 다만 수요는 시추 활동을 따라간다. 미국 리그 수는 {n(ex('rig'))}기로 1년 전보다 {n(ex('rig_chg'))}기 늘었지만[R1], 같은 전지를 만드는 Ultralife의 3분기 석유가스 매출은 {p(-ex('ulbi_oil'),0)} 줄었다[P2]. 두 신호가 엇갈려 고온전지 성장률을 {p(X('Revenue','g_high_temp',3),0)}에서 {p(X('Revenue','g_high_temp',7),0)}로 낮춰 간다.</p>
<h3>경쟁 구도와 공급 여건</h3>
{table(["시장", "비츠로셀의 위치", "경쟁과 공급", "추정에 반영한 점"], [
["스마트미터용", f"세계 1위, 점유율 약 {p(ex('share_smart'),0)}", f"상위 3사가 약 {p(ex('share_top3'),0)}. Saft와 Tadiran은 모두 TotalEnergies 계열, 중국 EVE Energy도 생산", "점유율 확대를 가정하지 않음"],
["시추용", f"고온전지 세계 2위, Innova 북미 팩 점유율 약 {p(ex('share_innova'),0)}", "북미 경쟁사 화재로 생긴 대체 수요는 경쟁사 복귀 때 줄어들 수 있음 [N16]", "2028년 이후 성장률 둔화"],
["군용", "국내는 소수 업체만 공급, 1993년부터 납품", "해외는 Saft가 주요 경쟁사 [D1]", "계약이 확인된 인도 물량을 2027년에 반영"],
["원재료", f"리튬메탈 연 {n(ex('li_use'))}톤을 전량 중국에서 수입", f"2~3년 안에 {n(ex('li_self'))}톤 자체생산 목표", "절감 효과는 강세 시나리오에만 반영"]], left=(0, 1, 2, 3), widths=["11%", "27%", "36%", "26%"])}
{src("한국IR협의회, 분기보고서, 이데일리 [K1][D1][N16]. 점유율은 외부 기관 추정")}
</div>"""

# ------------------------------------------------------------------ 3. 최근 실적과 기존 사업
noi = [("금융자산 평가손익", hs("no_val")), ("외환손익", hs("no_fx")), ("화재손실", hs("no_fire")), ("금융자산 실현손익", hs("no_real")), ("순이자", hs("no_int")), ("기타", hs("no_oth"))]
sgar = lambda i: q_("q_gpm", i) - q_("q_opm", i)
sga3 = hs("i_sga") / hs("i_revenue")
b = lambda k, c="C": hs("b_" + k, c)
page3 = f"""<div class="page"><h2>최근 실적과 기존 사업의 성장</h2>
<h3>1~9월 매출 {p(R9G)} 증가 가운데 물량이 설명하는 부분은 절반 이하</h3>
<p>연결 매출 증가율 {p(R9G)}는 물량과 신제품 {by('gd_org')*100:.1f}%포인트, 환율 {by('gd_fx')*100:.1f}%포인트, Innova 인수 {by('gd_inn')*100:.1f}%포인트로 나뉜다. 인수 효과는 4분기부터, 환율 효과는 2027년에 사라지거나 반대로 바뀐다. 앞으로의 성장률은 물량 증가율 {p(by('cc_all'))}에서 출발해야 한다.</p>
{table(["억원"] + QL, [["매출"] + [n(q_("q_rev", i)) for i in range(4, 11)], ["증가율 (전년 동기)"] + [p(q_("q_yoy", i)) for i in range(4, 11)], ["영업이익"] + [n(q_("q_op", i)) for i in range(4, 11)], ["영업이익률"] + [p(q_("q_opm", i)) for i in range(4, 11)], ["순이익"] + [n(q_("q_ni", i)) for i in range(4, 11)], ["원달러 평균 (원)"] + [n(q_("q_fx", i)) for i in range(4, 11)]], {0: "b", 2: "b"})}
{src(f"S&P Global, 분기보고서, 한국은행, X-Rates [S1][D1][M3][M4]. 2Q26에는 임원 퇴직금 약 {n(am('severance'))}억원 포함 [N7]")}
<div class="two"><div>{cap("매출총이익률과 판관비율")}{C.lines(QL, [[q_("q_gpm", i) for i in range(4, 11)], [sgar(i) for i in range(4, 11)]], [C.BLUE, C.ORANGE], ["매출총이익률", "판관비율"], h=150)}{src("S&P Global, 분기보고서 [S1][D1]")}</div>
<div><h3>영업이익률 30%는 낮은 판관비 덕분</h3><p>매출총이익률은 1분기 {p(q_('q_gpm',8))}에서 3분기 {p(q_('q_gpm',10))}로 두 분기 연속 내렸다. 그런데도 영업이익률이 1분기 {p(q_('q_opm',8))}보다 높은 {p(q_('q_opm',10))}를 기록한 것은 판관비율이 1분기 {p(sgar(8))}에서 {p(sga3)}로 떨어졌기 때문이다. 환율 하락과 열전지 비중 확대가 매출총이익률에 먼저 나타난 것으로 해석하며, 판관비가 1분기 수준으로 돌아가면 영업이익률은 {p(q_('q_gpm',10) - sgar(8))}가 된다.</p></div></div>
<div class="two"><div>{cap("3Q26 영업외손익", f"억원, 합계 {n(hs('no_sum'),1)}")}{C.hbars(noi, h=128)}{src("분기보고서 연결 주석 30, 31 [D1]")}</div>
<div><h3>순이익 급감은 달러 자산의 환산손실로 대부분 설명</h3>
<p>3분기 순이익은 {n(hs('i_net_income'))}억원으로 {p(-hs('i_net_income','E'),0)} 줄었다. 회사는 2025년 말 달러 순자산 {hs('usd_net'):.0f}백만 달러를 보유했고, 분기 말 환율은 6월 {n(raw('fx','usd_jun'))}원에서 9월 {n(raw('fx','usd_sep'))}원으로 내렸다. 이 잔액이 유지됐다면 손실은 약 {n(-hs('fx_est'))}억원으로, 공시된 평가손익과 외환손익 합계 {n(-hs('fx_act'))}억원 손실과 비슷하다. 9월 말 이후 환율 하락은 {p(1 - SPOT/raw('fx','usd_sep'))}에 그쳐 4분기 추가 손실은 작을 것으로 본다. [D5][M8][M9]</p></div></div>
<h3>재고와 선급금은 4분기에 확인할 항목</h3>
{table(["억원", "2025년 말", "2026년 9월 말", "증감", "2026년 말 추정", "추정 방법"], [["매출채권", n(b('receivables','D')), n(b('receivables')), n(b('receivables','E')), n(X('NWC','ar',2)), f"매출의 {am('dso'):.0f}일분"], ["재고자산", n(b('inventory','D')), n(b('inventory')), n(b('inventory','E')), n(X('NWC','inv',2)), f"매출원가의 {am('dio'):.0f}일분"], ["선급금", n(b('advances','D')), n(b('advances')), n(b('advances','E')), n(X('NWC','adv',2)), f"매출원가의 {am('dadv'):.0f}일분. 2025년에도 연말에 정산"], ["매입채무", n(b('payables','D')), n(b('payables')), n(b('payables','E')), n(X('NWC','ap',2)), f"매출원가의 {am('dpo'):.0f}일분"], ["순운전자본", n(X('NWC','nwc','F')), n(X('NWC','nwc')), n(X('NWC','nwc') - X('NWC','nwc','F')), n(X('NWC','nwc',2)), ""]], {4: "s"}, left=(0, 5), widths=["15%", "13%", "15%", "11%", "16%", "30%"])}
{src("분기보고서, 자체 추정 [D1]")}
</div>"""

# ------------------------------------------------------------------ 4. 추정과 환율, 외부 전망
cg = lambda k, j: X("Costs", k, j)
pct = lambda k, j: p(cg(k, j) / cg("arev", j))
E = lambda r, c: v("Estimates", f"{c}{r}")
biz = [("스마트미터", ["r_bobbin"], "g_bobbin"), ("고온전지", ["r_high_temp"], "g_high_temp"), ("앰플전지", ["r_ampoule"], "g_ampoule"), ("열전지", ["r_thermal"], "g_thermal"), ("Wound, EDLC, 운송 등", ["r_wound", "r_other", "r_service"], None), ("Innova (연결 조정 후)", ["inn", "elim"], "g_inn"), ("신사업", ["nb"], None)]
grow = lambda g: f"{X('Revenue',g,3)*100:.0f}% → {X('Revenue',g,7)*100:.0f}%" if g else "2% → 2~4%"
seg = lambda keys, j: sum(X("Revenue", k, j) for k in keys)
page4 = f"""<div class="page"><h2>실적 추정과 환율</h2>
{cap("사업별 매출", "억원, 성장률은 고정환율 기준")}
{table(["", "2026E", "2027E", "2028E", "2029E", "2030E", "2031E", "성장률 2027 → 2031"], [[lab] + [n(seg(k, j)) for j in FY] + [grow(g) if lab != "신사업" else "목표 1년 지연"] for lab, k, g in biz] + [["합계"] + [n(X("Revenue", "rev", j)) for j in FY] + [""]], {7: "s"}, widths=["22%"] + ["10%"] * 6 + ["18%"])}
{src("자체 추정. 성장률은 작성자 가정이며 근거는 재무모델 Assumptions 시트에 기재. 2쪽의 실제 성장률과 외부 시장 전망 사이에서 설정")}
<div class="two"><div>{cap("기존 사업 비용 구조", "매출 대비, Innova와 신사업 제외")}
{table(["", "1~9월 2026A", "2027E", "2031E", "추정 방법"], [["재료비", pct('mat',0), pct('mat',3), pct('mat',7), f"물량 비례, 일부 달러 연동"], ["열전지 매입원가", pct('thc',0), pct('thc',3), pct('thc',7), f"열전지 매출의 {p(by('gr'),0)}"], ["인건비", pct('lab',0), pct('lab',3), pct('lab',7), "임금 4%, 인원 증가"], ["외주비와 전력비", pct('var',0), pct('var',3), pct('var',7), "물량 비례"], ["수출비용과 경비", p((cg('ex',0)+cg('fix',0))/cg('arev',0)), p((cg('ex',3)+cg('fix',3))/cg('arev',3)), p((cg('ex',7)+cg('fix',7))/cg('arev',7)), "물가와 물량에 일부 연동"], ["상각 전 이익률", p(cg('aem',0)), p(cg('aem',3)), p(cg('aem',7)), "1~9월에 퇴직금 포함"]], {5: "s"}, left=(0, 4), widths=["27%", "13%", "11%", "11%", "38%"])}
{src("분기보고서 연결 주석 28, 29, 자체 추정 [D1]")}</div>
<div>{cap("환율별 주당 가치", "원, 다른 가정은 유지")}{C.columns(["1,240원", "1,290원", "1,340원", "1,390원", "1,440원", f"{n(FX9)}원"], [[cs(k) for k in ("fx1240", "fx1290", "base", "fx1390", "fx1440", "fx9m")]], [[C.LIGHT, C.LIGHT, C.BLUE, C.LIGHT, C.LIGHT, C.LIGHT]], h=160, ref=PRICE, ref_label=f"기준주가 {n(PRICE)}원")}{src(f"자체 추정. {n(FX9)}원은 2026년 1~9월 평균")}</div></div>
<h3>재료비의 달러 연동이 매출 감소의 일부만 상쇄한다</h3>
<p>별도 매출의 {p(v('Base_Year', f"G{M['GT']}"),0)}가 달러에 노출된 반면, 달러에 연동되는 비용은 재료비의 {UM}로 매출의 약 {p(cg('mat',0)*am('umat')/cg('arev',0),0)}다. 재료비 비율은 2025년 말 매입채무의 달러 비중을 쓴 대용치여서 50%로 낮추면 적정가치는 {h2(cs('um50'))}원, 90%로 높이면 {h2(cs('um90'))}원이 된다. 이 비용 구조로 2025년 1~9월을 되돌려 계산하면 영업이익이 실제보다 {p(by('back_err'))} 높게 나온다. [D5]</p>
<h3>IBK투자증권보다 2027년 영업이익을 {n(E(38,'C') - E(42,'C'))}억원 낮게 보는 이유</h3>
<div class="two"><div>{table(["2027E 매출, 억원", "IBK", "자체", "환율", "물량"], [[E(r,'B'), n(E(r,'C')), n(E(r,'D')), n(E(r,'F')), n(E(r,'G'))] for r in range(31, 36)], {4: "s"})}
{src(f"IBK투자증권(7월 22일), 자체 추정 [N14][M10]. IBK 환율은 발표 달 평균 {n(raw('fx','usd_jul'))}원으로 간주")}</div>
<div>{table(["2027E 영업이익, 억원", ""], [["IBK 추정", n(E(38,'C'))], ["환율 효과", n(E(39,'C'))], ["물량과 수주 차이", n(E(40,'C'))], ["원가율과 판관비율 차이", n(E(41,'C'))], ["자체 추정", n(E(42,'C'))]], {4: "s"})}
{src(f"자체 추정. 물량 차이에는 공헌이익률 {p(E(40,'C')/E(35,'G'),0)}를 적용한 작성자 가정")}</div></div>
{cap("외부 전망과 비교", "억원, 원")}
{table(["", "작성일", "2026E 매출", "2026E 영업이익", "2027E 매출", "2027E 영업이익", "2027E EPS"], [["회사 가이던스", "11월 13일", GR_.replace("억원", ""), GO_.replace("억원", ""), "", "", ""], ["컨센서스 (한국경제 집계)", "8월 28일", n(E(9,'D')), n(E(9,'E')), n(E(9,'F')), n(E(9,'G')), ""], ["삼성증권", "11월 13일", n(E(6,'D')), n(E(6,'E')), "미확인", "미확인", "미확인"], ["자체 추정", "12월 22일", n(E(11,'D')), n(E(11,'E')), n(E(11,'F')), n(E(11,'G')), n(E(11,'H'))]], {3: "s"}, widths=["22%", "12%", "14%", "14%", "13%", "13%", "12%"])}
{src(f"디일렉, 한국경제, CNews, 자체 추정 [N2][N9][N6]. 컨센서스는 3분기 실적 발표 이전 집계. 삼성증권은 언론 인용으로 확인한 수치만 표시")}
</div>"""

# ------------------------------------------------------------------ 5. 증설과 DCF
D = lambda k, j=0: X("DCF", k, j)
K = lambda k, j: X("CAPEX_DA", k, j)
SENS = M["SENS"]
sens = []
for i in range(1, 7):
    sens.append([p(v("Cases", f"B{SENS + i}"), 2)] + [(f"<b>{n(v('Cases', f'{c}{SENS + i}'))}</b>" if i == 3 and c == "E" else n(v("Cases", f"{c}{SENS + i}"))) for c in "CDEFG"])
sh1 = D("ns") / 10000
page5 = f"""<div class="page"><h2>증설 투자와 DCF</h2>
<h3>신사업 매출이 기본 추정의 {EVEN/NBASE:.2f}배가 되어야 투자비를 회수</h3>
<div class="two"><div>{cap("2031E 신사업 매출과 주당 가치", "원")}{C.breakeven([(0, cs('nb0')), (NBASE, cs('base'))], cs('noexp'), EVEN)}{src("자체 추정. 이익률과 투자 시점은 기본 추정과 같다는 조건")}</div>
<div><p>기업가치 제고 계획의 2030년 신규사업 비중 {p(ex('tgt_new'),0)}는 {n(ex('tgt_rev30')*ex('tgt_new'))}억원이고[D4], IR 목표는 드론용 전지 {n(ex('drone_tgt'))}억원과 커패시터 {n(ex('cap_tgt'))}억원이다[N2]. 두 목표의 차이가 크고 계약이 확인되지 않아, 공시 목표를 1년 늦게 달성하는 것을 기본으로 둔다.</p>
<p>회사는 이익률을 제시하지 않았다. 기본은 2031년 상각 전 이익률 {p(X('Costs','ne',7)/X('Revenue','nb',7),0)}이며, 20%로 낮아지면 손익분기 매출은 {ten(v('NewBiz','C38'))}억원으로 올라간다. 1~9월 유형자산 취득은 {n(v('NewBiz','C11'))}억원으로 연간 계획 {n(v('NewBiz','C10'))}억원의 {p(v('NewBiz','C12'),0)}다. 증설분이 따로 공시되지 않아 {n(PLAN)}억원 전액을 앞으로의 지출로 보았다. [D1]</p></div></div>
{cap("잉여현금흐름", "억원")}
{table(["", "4Q26E", "2027E", "2028E", "2029E", "2030E", "2031E"], [[lab] + [n(D(k, j)) for j in (1, 3, 4, 5, 6, 7)] for lab, k in (("영업이익", "ebit"), ("세금 (23%)", "tax"), ("상각비", "da"))] + [["유지보수 등 CAPEX"] + [n(-(K('tot', j) - K('exp', j))) for j in (1, 3, 4, 5, 6, 7)], ["증설 CAPEX"] + [n(-K('exp', j)) for j in (1, 3, 4, 5, 6, 7)], ["순운전자본 변동"] + [n(D('dn', j)) for j in (1, 3, 4, 5, 6, 7)], ["잉여현금흐름"] + [n(D('fcff', j)) for j in (1, 3, 4, 5, 6, 7)], ["할인기간 (년)"] + [f"{D('n', j):.2f}" for j in (1, 3, 4, 5, 6, 7)], ["현재가치"] + [n(D('pv', j)) for j in (1, 3, 4, 5, 6, 7)]], {6: "s"})}
{src(f"자체 추정. 평가기준일은 12월 22일. 4Q26 현금흐름 가운데 이후 {n(D('d2'))}일분만 할인하고 앞의 {n(D('d1'))}일분은 순금융자산에 더함. 기중에 고르게 발생한다고 보고 할인")}
<div class="two"><div>{cap("영업가치에서 주주가치까지")}
{table(["", "억원", "주당 (원)"], [[lab, n(x), n(x / sh1)] for lab, x in (("추정기간 현재가치", D('spv')), ("영구가치 현재가치", D('ptv')), ("영업가치", D('ev')), ("금융자산, 9월 말", D('fin')), ("12월 22일까지 현금흐름", D('roll')), ("달러 금융자산 환율 변동", D('rev')), ("리스부채", D('ls')), ("순확정급여부채 (세후)", D('pn')), ("주주가치", D('eq')))], {2: "s", 8: "s"})}
{src(f"분기보고서, 사업보고서, 자체 추정 [D1][D5]. 차입금 없음. 소송은 6쪽에서 별도 표시")}</div>
<div>{cap("할인율")}
{table(["", "값", "근거"], [["무위험수익률", p(wa('rf'), 2), "국고채 10년 [M5]"], ["베타", f"{wa('badj'):.2f}", f"5년 {wa('braw'):.2f}를 1 쪽으로 조정 [S3]"], ["시장위험프리미엄", p(wa('mrp'), 2), "한국공인회계사회 [M6]"], ["목표 부채비중", p(wa('wd'), 0), "차입금 없음"], ["WACC", p(WACC, 2), "자기자본비용과 같음"]], {4: "s"}, left=(0, 2))}
{cap("WACC와 영구성장률", "주당 원")}
{table([""] + [p(v('Cases', f'{c}{SENS}')) for c in "CDEFG"], sens)}
{src("자체 추정. 비교기업 베타로 계산한 WACC는 " + p(v('WACC','E26')))}</div></div>
<p>영구가치는 2031년 세후 영업이익에서 성장에 필요한 재투자 {p(D('rr'),0)}를 빼고 계산했다. 재투자율은 영구성장률 {p(am('tg'),0)}를 신규투자 수익률 {p(am('ronic'),0)}로 나눈 값으로, 2031년 추정 ROIC {p(K('roic',7),0)}보다 낮은 수익률을 적용했다. 2031년 영업이익률 {p(X('Costs','opm',7))}는 2024~2025년 평균 {p((X('Costs','opm','E')+X('Costs','opm','F'))/2)}보다 낮다. 영구가치 비중 {p(D('tvs'),0)}는 투자가 앞쪽에 몰린 결과이며, 영구구간 이익률이 2%포인트 낮아지면 적정가치는 {h2(osn('tm'))}원이다.</p>
</div>"""

# ------------------------------------------------------------------ 6. 상대가치, 시나리오, 리스크
cp = lambda r, c: v("Comps", f"{c}{r}")
ff = [(cp(r, "B"), cp(r, "C"), cp(r, "F"), cp(r, "E")) for r in range(24, 29)]
S3 = ("bear", "base", "bull")
page6 = f"""<div class="page"><h2>상대가치, 시나리오, 의견 변경 조건</h2>
{cap("평가방법별 주당 가치", "원")}{C.football(ff, PRICE, VAL, h=138)}
{src("자체 추정, StockAnalysis, SEC [P1][P2][P3][P4]. 비교기업은 EnerSys, EVE Energy, Maxell이며 주가는 12월 18~22일 기준")}
<p>비교기업 EV/EBITDA 중앙값 {cp(10,'O'):.1f}배를 적용하면 {h2(cp(26,'E'))}원으로 DCF와 비슷하다. 비츠로셀의 영업이익률 {p(cp(11,'L'),0)}는 비교기업 중앙값 {p(cp(10,'L'),0)}를 크게 웃돌지만, 앞으로 2년은 증설로 잉여현금흐름이 이익을 밑돌아 높은 배수를 주기 어렵다. EnerSys가 Ultralife를 인수한 {cp(19,'H'):.1f}배는 경영권 프리미엄 {p(cp(19,'I'),0)}가 포함된 가격이라 소수지분 가치에는 쓰지 않았다.</p>
<div class="two"><div>{cap("시나리오")}
{table(["", "약세", "기본", "강세"], [["원달러 환율 (원)"] + [n(X('Revenue','p_fx',0,c)) for c in S3], ["스마트미터 성장률, 2027E"] + [p(X('Revenue','g_bobbin',3,c),0) for c in S3], ["고온전지 성장률, 2027E"] + [p(X('Revenue','g_high_temp',3,c),0) for c in S3], ["2031E 신사업 매출 (억원)"] + [n(X('Revenue','nb',7,c)) for c in S3], ["2027E 영업이익 (억원)"] + [n(X('Costs','ebit',3,c)) for c in S3], ["2031E 영업이익 (억원)"] + [n(X('Costs','ebit',7,c)) for c in S3], ["주당 가치 (원)"] + [n(x) for x in (BEAR, VAL, BULL)], ["기준주가 대비"] + [p(x / PRICE - 1) for x in (BEAR, VAL, BULL)]], {6: "s"})}
{src("자체 추정. 각 시나리오는 모델 전체를 다시 계산한 결과")}</div>
<div>{cap("3년 보유 시 연 수익률", "2029년 12월 매도")}
{table(["매도 P/E", "약세", "기본", "강세"], [[f"{m}배"] + [p(irr(m, c)) for c in "GFH"] for m in (10, 12, 15, 18)])}
{src("자체 추정. 기준주가 매수, 매년 4월 배당 수령, 날짜별 현금흐름으로 계산. 세금과 거래비용 제외")}
<p>기본 추정에서 자기자본비용만큼 벌려면 3년 뒤에도 P/E가 18배를 넘어야 한다.</p></div></div>
<h3>리스크와 가치 영향</h3>
{table(["리스크", "가치 영향", "확인할 내용"], [
["원화 강세", f"50원 하락마다 약 {ten(imp('fx50'))}원 감소", "환헤지 파생상품이 없음. 달러 매입 비중과 판가 조정 조건"],
["신사업 매출 지연", f"투자 후 매출이 없으면 {h2(cs('nb0'))}원", f"2028년 이후 투자 {n(sum(K('exp', j) for j in range(4, 8)))}억원은 수주에 따라 조정할 여지"],
["판가와 제품 구성", f"기존 사업 이익률 2%포인트 하락 시 {h2(cs('m_dn'))}원", "분기 매출총이익률, 열전지 비중"],
["Itron 손해배상 소송", f"청구액 전액 부담 시 {n(cs('base') - osn('itron'))}원 감소", "1심 진행 중 [N3]"],
["공장 화재 재발", f"연 3% 확률로 1년 이익을 잃는다고 보면 {n(round(cs('base') - osn('fire'), -1))}원 감소", "8월 창고 화재 후 이틀 만에 조업 재개. 재고의 보험 대상 여부 [N12]"]], left=(0, 1, 2), widths=["20%", "38%", "42%"])}
{src("자체 추정. 소송과 화재는 확률의 근거가 약해 적정가치에 넣지 않고 따로 표시")}
<h3>투자의견을 바꿀 조건</h3>
{table(["", "조건"], [["긍정으로", f"주가 {n(BUY)}원 이하. 또는 신사업 공급계약으로 2031년 매출 {ten(EVEN)}억원 이상을 예상할 수 있을 때. 또는 원달러 1,340원 부근에서도 매출총이익률 38% 이상이 두 분기 이어질 때"], ["부정으로", f"주가 {n(SELL)}원 이상. 또는 환율이 1,250원 아래로 내려가고 2027년 매출총이익률이 35%를 밑돌 때. 또는 계약 없이 2028년 투자가 계획대로 집행될 때"]], left=(0, 1), widths=["12%", "88%"])}
{src("투자의견 기준은 적정가치와 주가의 차이 15%")}
</div>"""

# ------------------------------------------------------------------ 부록
A_ = lambda k: am(k)
appx = f"""<div class="page"><h2>부록 1. 요약 재무와 주요 가정</h2>
{cap("요약 재무", "억원, 원")}
{table([""] + YR, [row("매출", "Costs", "rev", n), row("매출원가", "Costs", "cogs", n), row("판매비와관리비", "Costs", "sga", n), row("영업이익", "Costs", "ebit", n), row("EBITDA", "Costs", "ebitda", n), row("순이익", "Costs", "ni", n), row("EPS", "Costs", "eps", n), ["주당 배당금", "", ""] + [n(X('Costs','dps',j)) for j in FY], row("자본총계", "Costs", "eq", n), row("CAPEX", "CAPEX_DA", "tot", n), row("상각비", "CAPEX_DA", "da", n), ["순운전자본", "", n(X('NWC','nwc','F'))] + [n(X('NWC','nwc',j)) for j in FY], ["순금융자산 (기말)", "", ""] + [n(D('bal', j)) for j in FY], row("매출원가율", "Costs", "cr", p), row("영업이익률", "Costs", "opm", p), row("ROE", "Costs", "roe", p), ["ROIC", "", "", ""] + [p(K('roic', j)) for j in range(3, 8)]], {0: "b", 3: "b", 6: "b"}, est=3)}
{src("S&P Global, 분기보고서, 자체 추정 [S1][S2][D1]. 2026E는 1~9월 실적과 4분기 추정의 합")}
{cap("가정의 성격 구분")}
{table(["구분", "항목", "값", "근거"], [
["공시", "수출 비중, 비용의 성격별 분류, 자산별 상각", "", "2026년 3분기 분기보고서 [D1]"],
["공시", "달러 자산과 부채, 환율 10% 변동 영향", f"{n(by('fx10'))}억원", "2025년 사업보고서 [D5]"],
["공시", "배당성향", p(am('payout'), 0) + " 이상", "2026~2028년 연결 순이익 기준 [D3]"],
["외부 자료", "수출 중 달러 거래 비중", p(am('usd_share'), 0), f"한국IR협의회. 외화 매출채권의 달러 비중 {p(by('ar_usd'),0)}와 비슷 [K1]"],
["외부 자료", "시장위험프리미엄", p(am('mrp'), 2), "한국공인회계사회 설문 [M6]"],
["회사 계획", "증설 투자", f"{n(PLAN)}억원", "언론 보도. 별도 시설투자 공시는 확인하지 못함 [N1]"],
["공시 대용치", "재료비의 달러 연동", p(am('umat'), 0), "2025년 말 매입채무의 달러 비중. 재료비 통화 구성은 비공시"],
["작성자 가정", "원달러 환율, 2027년 이후", f"{n(FX27)}원", f"12월 22일 {n(SPOT,1)}원 유지 [M2]"],
["작성자 가정", "제품별 성장률, 신사업 매출과 이익률", "", "4쪽과 5쪽. 회사 목표를 그대로 쓰지 않음"],
["작성자 가정", "임금 상승률, 인원 탄력성, 고정비", "4%, 0.4배, 2%", f"2025년 1~9월 재현 오차 {p(by('back_err'))}"],
["작성자 가정", "영구성장률, 신규투자 수익률", f"{p(am('tg'),0)}, {p(am('ronic'),0)}", f"수익률을 WACC로 낮추면 {h2(osn('ronic_w'))}원"]], left=(0, 1, 3), widths=["12%", "33%", "15%", "40%"])}
{src("값과 계산 근거는 재무모델 Assumptions, Base_Year 시트에 기재")}
</div>
<div class="page"><h2>부록 2. 자료의 한계와 출처</h2>
<p>회사는 제품별 영업이익률, 원재료 매입 통화, 가동률, 증설 투자의 이익률을 공시하지 않는다. 이 보고서는 해당 수치를 만들어 쓰지 않고 공시된 비용 총액과 비중으로 추정했으며, 그만큼 제품 구성 변화가 이익률에 주는 영향은 열전지처럼 공시로 확인되는 부분만 반영했다. 3분기 말 통화별 자산 잔액도 공시되지 않아 2025년 말 수치를 썼다.</p>
<p>연간 실적과 비교기업 지표 일부는 원문이 아닌 S&P Global 집계를 사용했다. 기준주가는 12월 23일 장중가와 등락폭에서 계산한 12월 22일 종가이며, EnerSys 주가는 12월 18일 종가다. 원캐나다달러 평균은 공시된 무형자산 상각액에서 역산했다. 증권사 추정치는 보고서 원문(IBK투자증권)과 언론 인용(삼성증권)을 구분해 표시했고, 삼성증권의 2027년 추정은 확인하지 못했다.</p>
SOURCES
<p style="margin-top:8pt">취업 포트폴리오용 개인 분석이며 투자 권유가 아니다. 자료 정리와 계산 코드 작성에 AI 도구를 사용했고, 계산은 Excel 수식과 별도 Python 계산을 대조해 확인했다. 공개된 자료만 사용했다.</p>
</div>"""


def sources(ids):
    key = lambda s: ("DKSMNPR".index(s[0]), int(s[1:]))
    rows = [[f"[{i}]", SRC[i][1], SRC[i][2], str(SRC[i][3] or "")[:10]] for i in sorted(ids, key=key)]
    return table(["번호", "제공자", "자료", "날짜"], rows, left=(0, 1, 2, 3), widths=["8%", "28%", "50%", "14%"])


# ------------------------------------------------------------------ 실적 업데이트
q2 = lambda k: q_(k, 9)
ru = []
for lab, k, qk in (("매출", "revenue", "q_rev"), ("매출총이익", "gross_profit", None), ("영업이익", "operating_income", "q_op"), ("세전이익", "pretax", None), ("순이익", "net_income", "q_ni")):
    a2 = q2(qk) if qk else (q2("q_rev") - q2("q_cogs") if k == "gross_profit" else None)
    ru.append([lab, n(hs("i_" + k)), n(hs("i_" + k, "D")), sg(hs("i_" + k, "E")), n(a2) if a2 else "", sg(hs("i_" + k) / a2 - 1) if a2 else "", n(hs("i_" + k, "F")), n(hs("i_" + k, "G")), sg(hs("i_" + k, "H"))])
dp = lambda a_, b_: f"{(a_ - b_) * 100:+.1f}%p"
ru.insert(2, ["매출총이익률", p(q_("q_gpm", 10)), p(q_("q_gpm", 6)), dp(q_("q_gpm", 10), q_("q_gpm", 6)), p(q2("q_gpm")), dp(q_("q_gpm", 10), q2("q_gpm")), p(hs('i_gross_profit','F')/hs('i_revenue','F')), p(hs('i_gross_profit','G')/hs('i_revenue','G')), dp(hs('i_gross_profit','F')/hs('i_revenue','F'), hs('i_gross_profit','G')/hs('i_revenue','G'))])
ru.insert(4, ["영업이익률", p(hs("i_opm")), p(hs("i_opm", "D")), dp(hs("i_opm"), hs("i_opm", "D")), p(q2("q_opm")), dp(hs("i_opm"), q2("q_opm")), p(hs("i_opm", "F")), p(hs("i_opm", "G")), dp(hs("i_opm", "F"), hs("i_opm", "G"))])
r4, o4 = X("Revenue", "rev", 1), X("Costs", "ebit", 1)
r4p, o4p = q_("q_rev", 7), q_("q_op", 7)
OLD = json.loads((ROOT / "data" / "previous.json").read_text(encoding="utf-8"))
chg = lambda lab, new, k, f=n: [lab, f(OLD[k]), f(new), sg(new / OLD[k] - 1)]
upd = f"""
<div class="top"><span>실적 업데이트, 2026년 3분기</span><span>2026년 12월 23일, 임민하</span></div>
<h1>비츠로셀 <span>082920 KQ</span></h1>
<div class="lead">영업이익 {n(hs('i_operating_income'))}억원으로 증가, 매출총이익률은 두 분기 연속 하락</div>
<p>투자의견 {RATING}, 적정가치 {n(VAL)}원(기준주가 {n(PRICE)}원 대비 {p(UP)}). 3분기 영업이익률은 {p(hs('i_opm'))}로 높지만 판관비 감소의 영향이 크다. 4분기에는 환율 하락이 온전히 반영돼 영업이익이 전년보다 {p(o4 / o4p - 1)} 늘어나는 데 그칠 전망이다.</p>
{table(["억원", "3Q26", "3Q25", "전년 대비", "2Q26", "전 분기 대비", "1~9월 26", "1~9월 25", "전년 대비"], ru, {0: "b", 3: "b", 6: "b"})}
{src(f"분기보고서, S&P Global [D1][S1]. 2Q26 영업이익에는 임원 퇴직금 약 {n(am('severance'))}억원 포함 [N7]")}
<div class="two"><div><h3>영업: 물량은 견조, 이익률의 질은 약화</h3><p>1~9월 별도 매출은 환율을 고정해도 {p(by('cc_all'))} 늘었다. 고온전지가 {p(by('cc_high'),0)} 성장했고 스마트미터는 {p(by('cc_bobbin'),0)}에 그쳤다. 매출총이익률은 1분기 {p(q_('q_gpm',8))}, 2분기 {p(q_('q_gpm',9))}, 3분기 {p(q_('q_gpm',10))}로 내려왔다. 판관비율은 {p(sga3)}로 최근 7개 분기 가운데 가장 낮아 지속성을 확인해야 한다.</p></div>
<div><h3>영업외: 달러 자산 환산손실이 순이익을 줄임</h3><p>금융자산 평가손실 {n(-hs('no_val'))}억원과 외환손실 {n(-hs('no_fx'))}억원이 영업외손실 {n(-hs('no_sum'))}억원의 대부분이다. 분기 말 환율이 {p(1 - raw('fx','usd_sep')/raw('fx','usd_jun'))} 내린 결과로, 같은 폭의 하락이 반복되지 않으면 일회성에 가깝다. 창고 화재손실은 {n(-hs('no_fire'),1)}억원이다. [D1][M8][M9]</p></div></div>
<div class="two"><div>{cap("4분기 전망", "억원")}
{table(["", "4Q25", "4Q26E", "전년 대비", "삼성증권", "차이"], [["매출", n(r4p), n(r4), sg(r4 / r4p - 1), n(ex('sam_rev4')), sg(r4 / ex('sam_rev4') - 1)], ["영업이익", n(o4p), n(o4), sg(o4 / o4p - 1), n(ex('sam_op4')), sg(o4 / ex('sam_op4') - 1)], ["영업이익률", p(o4p / r4p), p(o4 / r4), dp(o4 / r4, o4p / r4p), p(ex('sam_op4') / ex('sam_rev4')), dp(o4 / r4, ex('sam_op4') / ex('sam_rev4'))]])}
{src("자체 추정, 삼성증권 11월 13일 추정(언론 인용) [N6][S1]")}
<p>4분기 평균 환율은 {n(raw('fx','usd_4q26'))}원으로 전년보다 {p(1 - raw('fx','usd_4q26')/raw('fx','usd_4q25'),0)} 낮다. 2026년 매출 {n(X('Revenue','rev',2))}억원과 영업이익 {n(X('Costs','ebit',2))}억원은 회사 목표 {GR_}과 {GO_}에 못 미친다. 삼성증권과는 이익률 전망이 같고 매출 전망이 다르다. [N2][M4]</p></div>
<div>{cap("추정치 변경", "억원, 원")}
{table(["", "12월 16일", "이번", "변화"], [chg("2026E 매출", X('Revenue','rev',2), "rev26"), chg("2026E 영업이익", X('Costs','ebit',2), "op26"), chg("2027E 매출", X('Revenue','rev',3), "rev27"), chg("2027E 영업이익", X('Costs','ebit',3), "op27"), chg("2027E EPS", X('Costs','eps',3), "eps27"), chg("적정가치", VAL, "value")], {5: "s"})}
{src(f"자체 추정. 2027년 하향은 환율 가정을 {n(OLD['fx27'])}원에서 {n(FX27)}원으로 낮춘 영향이 가장 큼")}</div></div>
<h3>4분기 실적에서 확인할 지표</h3>
{table(["지표", "추정", "판단 기준"], [["매출총이익률", p(1 - X('Costs','cr',1)), "38%를 넘으면 환율 영향이 가정보다 작다는 뜻. 기존 사업 이익률 2%포인트마다 주당 약 " + ten(cs('m_up') - cs('base')) + "원"], ["판관비", f"{n(X('Costs','sga',1))}억원", f"3분기 {n(hs('i_sga'))}억원에서 정상 수준으로 복귀하는지"], ["재고와 선급금", f"{n(X('NWC','inv',2) + X('NWC','adv',2))}억원", f"9월 말 {n(b('inventory') + b('advances'))}억원. 선급금이 연말에 정산되지 않으면 운전자본 가정을 높임"], ["신사업 공급계약", "확인된 계약 없음", f"2031년 매출 {ten(EVEN)}억원 이상을 뒷받침하는 규모인지"]], left=(0, 1, 2), widths=["16%", "17%", "67%"])}
<div class="src">자체 추정. 출처 번호는 링크로 연결되며 목록은 기업분석 보고서 부록 2에 있음. 취업 포트폴리오용 개인 분석이며 투자 권유가 아님</div>
"""

if __name__ == "__main__":
    body = page1 + page2 + page3 + page4 + page5 + page6 + appx
    ids = set(re.findall(r"\[([DSMNPRK]\d+)\]", body + upd))
    doc(body.replace("SOURCES", sources(ids)), "기업분석", ROOT / "reports" / "Vitzrocell_Equity_Research.pdf", "비츠로셀 기업분석")
    doc(upd, "2026년 3분기 실적 업데이트", ROOT / "reports" / "Vitzrocell_Earnings_Update.pdf", "비츠로셀 2026년 3분기 실적 업데이트")
