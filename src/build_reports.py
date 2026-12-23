"""재무모델의 계산 결과를 읽어 PDF 보고서 두 개를 만든다. 본문, 표, 차트의 숫자는 모델 셀과 원자료에서 가져온다."""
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
osp = lambda k: v("Cases", M["OS"][k].replace("G", "F"))
imp = lambda k: v("Cases", M["IM"][k])
rt = lambda k, c: v("Cases", f"{c}{M['RT'][k]}")
wa = lambda k: v("WACC", f"C{M['WR'][k]}")
E = lambda r, c: v("Estimates", f"{c}{r}")
sam = lambda k, c="fy2027": raw("samsung", k, c)
n = lambda x, d=0: "-" if round(x, d) == 0 else f"{x:,.{d}f}" if x > 0 else f"({abs(x):,.{d}f})"
p = lambda x, d=1: f"{x * 100:.{d}f}%" if round(x * 100, d) >= 0 else f"-{abs(x) * 100:.{d}f}%"
sg = lambda x, d=1: f"{x * 100:+.{d}f}%"
sn = lambda x: f"{x:+,.0f}"
h2 = lambda x: n(round(x, -2))
ten = lambda x: n(round(x, -1))

VAL, UP, PRICE, RATING = v("Summary", "C5"), v("Summary", "C6"), v("Summary", "C7"), v("Summary", "C8")
BEAR, BULL = v("Summary", "I5"), v("Summary", "I6")
assert v("Summary", "C11") == "모두 통과", "모델 검증을 먼저 확인"
VD = am("val_date")
WACC = wa("wacc")
FY = range(2, 8)
FX9, SPOT = by("fx9"), raw("fx", "usd_spot")
fxr = lambda c="base": [X("Revenue", "usd", j, c) for j in range(3, 8)]
fxt = lambda c="base": n(fxr(c)[0]) if len(set(fxr(c))) == 1 else f"{n(fxr(c)[0])}→{n(fxr(c)[-1])}"
FX27 = fxr()[0]
NFA, MCAP = X("DCF", "nf"), v("Comps", "G11")
SH, SHI = X("DCF", "ns"), raw("balance_3q26", "shares_issued", "sep_2026") / 1e4
EVEN, NBASE = v("NewBiz", "C31"), v("NewBiz", "C32")
BUY, SELL = round(VAL / 1.15, -2), round(VAL / .85, -2)
PLAN = am("exp_plan")
UM = p(am("umat"), 0)
GR_ = f"{n(ex('guide_rev_lo'))}~{n(ex('guide_rev_hi'))}"
GO_ = f"{n(ex('guide_op_lo'))}~{n(ex('guide_op_hi'))}"
YR = ["2024A", "2025A", "2026E", "2027E", "2028E", "2029E", "2030E", "2031E"]
R9G = hs("i_revenue", "H")
DAY = f"{VD.month}월 {VD.day}일"

CSS = """
@page { size: A4; margin: 13mm 15.5mm 13mm 15.5mm;
  @bottom-left { content: "비츠로셀 (082920) FOOT"; font: 7pt 'Noto Sans CJK KR'; color: #5E5A56; }
  @bottom-right { content: counter(page); font: 7pt 'Noto Sans CJK KR'; color: #5E5A56; } }
* { box-sizing: border-box; }
body { font: 9.5pt/1.56 'Noto Sans CJK KR'; color: #292929; margin: 0; }
i { font-style: normal; white-space: nowrap; } a { color: #5E5A56; text-decoration: none; font-size: 7.4pt; }
svg { display: block; }
.top { display: flex; justify-content: space-between; font-size: 8pt; color: #5E5A56; padding-bottom: 4pt; border-bottom: .6pt solid #292929; }
h1 { font: 700 23pt/1.2 'Noto Serif CJK KR'; margin: 9pt 0 0; } h1 span { font: 400 10pt 'Noto Sans CJK KR'; color: #5E5A56; margin-left: 4pt; }
.lead { font-size: 12pt; font-weight: 700; margin: 3pt 0 8pt; line-height: 1.42; }
.key { display: flex; border-top: 1.4pt solid #713743; border-bottom: .5pt solid #D9D5D1; margin: 0 0 9pt; padding: 5pt 0 6pt; }
.key div { flex: 1; padding: 0 9pt; border-left: .5pt solid #D9D5D1; } .key div:first-child { border: 0; padding-left: 0; flex: .7; } .key div:last-child { flex: 1.45; padding-right: 0; }
.key span { display: block; font-size: 8pt; color: #5E5A56; line-height: 1.4; } .key b { font-size: 14pt; line-height: 1.3; } .key .m b { color: #713743; }
h2 { font: 700 15pt/1.3 'Noto Serif CJK KR'; color: #713743; margin: 0 0 6pt; padding-bottom: 4pt; border-bottom: .6pt solid #292929; }
h3 { font-size: 10.4pt; margin: 8pt 0 1.5pt; line-height: 1.42; } h3:first-child { margin-top: 0; }
p { margin: 0 0 4pt; }
table { width: 100%; border-collapse: collapse; font-size: 8.5pt; line-height: 1.36; margin: 1.5pt 0; }
th { font-weight: 700; padding: 2.3pt 3.2pt; text-align: right; border-top: .8pt solid #292929; border-bottom: .5pt solid #292929; vertical-align: bottom; }
td { padding: 2.05pt 3.2pt; text-align: right; border-bottom: .4pt solid #D9D5D1; vertical-align: top; }
th:first-child, td:first-child, .l { text-align: left !important; }
tr:last-child td { border-bottom: .8pt solid #292929; } tr.b td { font-weight: 700; } tr.s td { font-weight: 700; background: #F3F1EE; }
td.e, th.e { border-left: .6pt dashed #8F8A84; } td b { color: #713743; }
.src { font-size: 7pt; color: #5E5A56; line-height: 1.42; margin: 1.5pt 0 5pt; } .src a { font-size: 1em; }
.cap { font-size: 9pt; font-weight: 700; margin: 5pt 0 2.5pt; } .cap span { font-weight: 400; color: #5E5A56; font-size: 8pt; }
.two { display: flex; gap: 7.4mm; } .two > div { flex: 1; min-width: 0; }
.page { break-before: page; } .side { flex: 0 0 51mm !important; } .side td { padding: 2.75pt 0; } .side tr:first-child td { border-top: .8pt solid #292929; }
"""


def table(head, rows, cls=None, left=(0,), widths=None, est=None):
    """est: 추정 구간이 시작되는 열 번호(세로 점선 표시)."""
    cls = cls or {}
    c = lambda i: " ".join(x for x in ("l" if i in left else "", "e" if i == est else "") if x)
    th = "".join(f'<th class="{c(i)}"{f" style=width:{widths[i]}" if widths else ""}>{x}</th>' for i, x in enumerate(head or []))
    tr = "".join(f'<tr class="{cls.get(j, "")}">' + "".join(f'<td class="{c(i)}">{x}</td>' for i, x in enumerate(r)) + "</tr>" for j, r in enumerate(rows))
    return f"<table>{'<tr>' + th + '</tr>' if head else ''}{tr}</table>"


cap = lambda t, u="": f'<div class="cap">{t} <span>{u}</span></div>'
src = lambda s: f'<div class="src">자료: {s}</div>'
SRC = {r[0]: r for r in W["Sources"].iter_rows(min_row=5, min_col=2, max_col=8, values_only=True) if r[0]}


def link(html):
    return re.sub(r"\[([DSMNPRK]\d+)\]", lambda m: f'<a href="{SRC[m[1]][5]}">[{m[1]}]</a>', html)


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


def doc(body, foot, out, title, pages):
    assert "·" not in re.sub(r"<[^>]+>", "", body), "중간점 사용"
    html = f'<html lang="ko"><head><meta charset="utf-8"><title>{title}</title><meta name="author" content="임민하"><style>{CSS.replace("FOOT", foot)}</style></head><body>{keep_words(link(body))}</body></html>'
    out.parent.mkdir(exist_ok=True)
    d = HTML(string=html).render()
    d.write_pdf(out)
    print(out.name, len(d.pages), "쪽", "" if len(d.pages) == pages else f"<- {pages}쪽이어야 함")


row = lambda lab, s, k, f, js=("E", "F", *FY): [lab] + [f(X(s, k, j)) for j in js]
q_ = lambda k, i: v("Hist", f"{L(3 + i)}{M['H'][k]}")  # i: 0=1Q24 ... 10=3Q26
QL = ["1Q25", "2Q25", "3Q25", "4Q25", "1Q26", "2Q26", "3Q26"]
irr = lambda m, c: v("Cases", f"{c}{M['IRR'][str(m)]}")
top = lambda a: f'<div class="top"><span>{a}</span><span>2026년 12월 23일, 임민하</span></div><h1>비츠로셀 <span>082920 KQ</span></h1>'
key = f"""<div class="key"><div class="m"><span>투자의견</span><b>{RATING}</b></div><div class="m"><span>적정가치</span><b>{n(VAL)}원</b></div><div><span>기준주가 ({DAY})</span><b>{n(PRICE)}원</b></div>
<div><span>{'상승' if UP >= 0 else '하락'} 여력</span><b>{sg(UP)}</b></div><div><span>약세 / 강세</span><b>{n(BEAR)} / {n(BULL)}원</b></div></div>"""

# ------------------------------------------------------------------ 1. 투자 판단과 실적 전망
OPX = [E(r, "C") for r in range(88, 94)]
g27, y27 = X("Revenue", "ccy", 3), X("Revenue", "yoy", 3)
page1 = f"""{top("기업분석, 일차전지와 방산 소재부품")}
<div class="lead">본업은 성장하지만 2027년 이익은 환율에 막힌다</div>{key}
<div class="two"><div>
<p>주가는 2027년 예상 이익의 {v('Comps','C30'):.1f}배다. 원달러 환율이 {ten(imp('fxneed'))}원까지 오르거나 기존 사업 이익률이 {imp('mneed')*100:.1f}%포인트 높아져야 설명되는 가격이다.</p>
<h3>1. 본업 성장을 환율이 상쇄한다</h3>
<p>2027년 매출은 환율을 고정하면 {p(g27)} 늘지만, 원달러가 2026년 평균 {n(X('Revenue','usd',2))}원에서 {n(FX27)}원으로 내려가 보고 기준으로는 {p(y27)} 증가에 그친다. 영업이익은 {n(X('Costs','ebit',2))}억원에서 {n(X('Costs','ebit',3))}억원으로 줄 전망이다. 회사는 환헤지 파생상품을 쓰지 않아 환율 50원마다 적정가치가 약 {ten(imp('fx50'))}원 움직인다. [D1]</p>
<h3>2. {n(PLAN)}억원 증설은 아직 가치를 더하지 못한다</h3>
<p>증설을 실행한 경우와 하지 않은 경우의 가치가 같아지려면 2031년 신사업 매출이 약 {ten(EVEN)}억원이어야 한다. 영업이익 손익분기가 아니라 투자비까지 회수하는 증분 NPV 기준이다. 회사 공시 목표에서 도출한 기본 추정은 {n(NBASE)}억원이고, 확정된 공급계약은 확인되지 않는다. [D4][N1][N2]</p>
<h3>3. 재무구조와 배당만으로 매수하기에는 비싸다</h3>
<p>순금융자산 {n(NFA)}억원은 시가총액의 {p(NFA/MCAP,0)}이고, 배당도 연결 순이익의 {p(am('payout'),0)} 이상으로 늘었다. 그래도 지금 사서 3년 뒤 P/E 15배에 팔면 연 수익률은 {p(irr(15,'F'))}로 자기자본비용 {p(WACC)}에 못 미친다. [D3]</p>
<p>의견은 재산정한 적정가치와 주가의 차이가 15%를 넘을 때 바꾼다. 현재 적정가치에서는 {n(BUY)}원 이하가 긍정, {n(SELL)}원 이상이 부정이다.</p>
</div><div class="side">{table(None, [["시가총액", f"{n(MCAP)}억원"], ["순금융자산", f"{n(NFA)}억원"], ["P/E, 2027E", f"{v('Comps','C30'):.1f}배"], ["EV/EBITDA, 2027E", f"{v('Comps','C31'):.1f}배"], ["ROE, 2026E", p(X('Costs','roe',2))],
["52주 최고 / 최저", f"{n(ex('hi52'))} / {n(ex('lo52'))}원"], ["최대주주 비츠로테크", p(ex('holder'))], ["발행주식", f"{n(SHI)}만주"], ["자기주식 차감 주식", f"{n(SH)}만주"], ["유동주식 비율", p(raw('facts','free_float_sh')/raw('balance_3q26','shares_issued','sep_2026'))]])}
<div class="src">자료: 분기보고서, 매일경제, Investing.com, 한국경제, 자체 추정 [D1][M13][M1]. 시가총액, 주주가치, 추정 EPS와 주당 가치는 모두 자기주식을 뺀 주식수로 계산. 유동주식은 최대주주 등과 자기주식을 제외한 기타주주 보유분</div></div></div>
{cap("2027년 영업이익 변화 요인", "억원")}{C.waterfall([("2026E", OPX[0], "total"), ("일회성 퇴직금", OPX[1], "delta"), ("본업 성장과 인건비 등", OPX[2], "delta"), ("환율", OPX[3], "delta"), ("상각과 준비비용", OPX[4], "delta"), ("2027E", OPX[5], "total")], hi=3, h=90)}
{src("자체 추정. 2026E와 2027E 막대는 아래를 생략함. 환율 효과는 모델에서 환율만 바꿔 다시 계산한 값")}
{cap("실적과 전망", "억원, 원, 배")}
{table([""] + YR, [row("매출", "Costs", "rev", n), row("증가율", "Revenue", "yoy", p), row("영업이익", "Costs", "ebit", n), row("영업이익률", "Costs", "opm", p), row("순이익", "Costs", "ni", n), row("EPS", "Costs", "eps", n), ["P/E"] + [f"{PRICE / X('Costs','eps',j):.1f}" for j in ("E", "F", *FY)], ["영업현금흐름 - CAPEX", n(hs("fcf", "F")), n(hs("fcf", "G"))] + [""] * 6, ["FCFF", "", "", ""] + [n(X("DCF", "fcff", j)) for j in range(3, 8)]], {0: "b", 2: "b", 5: "b"}, est=3, widths=["20%"] + ["10%"] * 8)}
{src("S&P Global, 사업보고서, 자체 추정 [S1][S2][D5]. EPS 실적은 공시 기본주당이익(가중평균 주식수, 무상증자 소급). 과거의 영업현금흐름 - CAPEX와 추정의 FCFF는 정의가 달라 행을 나눔")}
"""

# ------------------------------------------------------------------ 2. 사업 구조와 산업
gt = v("Base_Year", f"E{M['GT']}")
sh_ = lambda *g: p(sum(gb(x, "E") for x in g) / gt, 0)
usd = lambda g: p(gb(g, "G"), 0)
dfx = lambda *g: p(sum(gb(x, "E") * gb(x, "G") for x in g) / sum(gb(x, "E") for x in g), 0)
gg = lambda k, j=3: p(X("Revenue", k, j), 0)
page2 = f"""<div class="page"><h2>사업 구조와 산업</h2>
<h3>교체가 어려운 곳에 들어가는 전지, 공급사가 쉽게 바뀌지 않는 시장</h3>
<p>주력인 염화티오닐 일차전지는 자가방전이 적어 10년 넘게 쓸 수 있다. 계량기, 시추 장비, 유도무기처럼 교체와 고장 비용이 큰 곳에 쓰여 고객은 공장 실사와 장기 인증을 거쳐 공급사를 정한다. 한 번 채택되면 매출이 오래 이어지지만 신규 수요는 고객사의 교체 일정과 예산에 좌우된다.</p>
{table(["사업", "1~9월 매출", "비중", "달러 비중", "수요를 움직이는 요인", "성장률 근거와 2027E 가정"], [
["스마트미터 (Bobbin)", n(gb('bobbin','E')), sh_('bobbin'), usd('bobbin'), "유럽과 북미의 계량기 교체 주기", f"1~9월 {p(by('cc_bobbin'))}, 시장 전망 {ex('mkt_smart_lo')*100:.0f}~{ex('mkt_smart_hi')*100:.0f}%. 가정 {gg('g_bobbin')}"],
["고온전지", n(gb('high_temp','E')), sh_('high_temp'), usd('high_temp'), "북미 시추 활동, 경쟁사 공급 차질", f"1~9월 {p(by('cc_high'),0)}, 시장 전망 {ex('mkt_high_lo')*100:.0f}~{ex('mkt_high_hi')*100:.0f}%. 가정 {gg('g_high_temp')}"],
["앰플전지, 열전지", n(gb('ampoule','E') + gb('thermal','E')), sh_('ampoule', 'thermal'), dfx('ampoule', 'thermal'), "포탄 신관, 유도무기 수출", f"인도 BEL 계약 {ex('bel_usd'):.1f}백만 달러, 관계사 증설. 가정 {gg('g_ampoule')}와 {gg('g_thermal')}"],
["Wound (국내 군용)", n(gb('wound','E')), sh_('wound'), "1% 미만", "국내 군 조달 예산", f"예산 증가율 수준. 가정 {gg('g_wound')}"],
["EDLC, CR, 운송 등", n(gb('other','E') + gb('service','E')), sh_('other', 'service'), dfx('other', 'service'), "계량기 보조전원, 산업용", f"가정 {gg('g_other')}와 {gg('g_service')}"],
["별도 합계", n(gt), "100%", p(v('Base_Year', f"G{M['GT']}"), 0), "", ""],
["Innova (캐나다)", n(by('inn9')), "", "캐나다달러", "시추용 전지팩 수요", f"캐나다달러 기준 가정 {gg('g_inn')}"]], {5: "s"}, left=(0, 4, 5), widths=["17%", "10%", "7%", "10%", "23%", "33%"])}
{src("분기보고서, 한국IR협의회, 한국경제, IBK투자증권 [D1][D2][K1][N13][N14]. 매출은 억원, 성장률은 고정환율 전년 대비. 달러 비중은 공시된 수출 비중에 수출 중 달러 거래 90%를 곱한 값. 가정은 작성자")}
<div class="two"><div>{cap("실제 성장률과 시장 전망", "고정환율, 1~9월 전년 대비")}
{C.columns(["스마트미터", "고온전지"], [[by('cc_bobbin'), by('cc_high')], [(ex('mkt_smart_lo') + ex('mkt_smart_hi')) / 2, (ex('mkt_high_lo') + ex('mkt_high_hi')) / 2]], [C.ACCENT, C.LIGHT], ["비츠로셀", "시장 전망 중간값"], fmt=C.p1, h=116)}{src("분기보고서, 한국IR협의회, 자체 계산 [D1][D2][K1]. 시장 전망은 연평균")}</div>
<div>{cap("자체 생산품과 매입 상품의 매출총이익률", "2026년 1~9월")}
{C.columns(["자체 생산품", "매입 상품 (열전지 등)"], [[by('gm_prod'), by('gm_goods')]], None, fmt=C.p1, h=116, hi=1)}{src("분기보고서 연결 주석 27과 29에서 계산 [D1]")}</div></div>
<h3>방산 매출이 늘어도 이익 기여는 제품마다 다르다</h3>
<p>유도무기용 열전지는 관계사 비츠로밀텍이 만들고 비츠로셀은 사서 판다. 공시된 상품매출과 상품원가로 계산한 이익률은 {p(by('gm_goods'))}로 자체 생산품 {p(by('gm_prod'))}의 3분의 1에도 못 미친다. 2027년 7월 관계사의 생산능력이 두 배가 되면[N14] 열전지 매출은 빠르게 늘겠지만 이익 기여는 작다. 앰플전지는 직접 생산하므로 인도 수주가 이익으로 이어지는 폭이 더 크다.</p>
<h3>고온전지는 셀에서 팩으로 넓혔고, 인수 가격이 낮았다</h3>
<p>2025년 10월 캐나다 Innova를 {n(v('Comps','F20'))}억원에 인수해 시추용 전지팩까지 공급한다. 인수가는 2025년 영업이익의 {v('Comps','H20'):.1f}배다. 다만 수요는 시추 활동을 따라간다. 미국 리그 수는 {n(ex('rig'))}기로 1년 전보다 {n(ex('rig_chg'))}기 늘었지만[R1], 같은 전지를 만드는 Ultralife의 3분기 석유가스 매출은 {p(-ex('ulbi_oil'),0)} 줄었다[P2]. 두 신호가 엇갈려 고온전지 성장률을 {gg('g_high_temp')}에서 {gg('g_high_temp',7)}로 낮춰 간다.</p>
<h3>경쟁 구도와 공급 여건</h3>
{table(["시장", "비츠로셀의 위치", "경쟁과 공급", "추정에 반영한 점"], [
["스마트미터용", f"세계 1위, 점유율 약 {p(ex('share_smart'),0)}", f"상위 3사가 약 {p(ex('share_top3'),0)}. Saft와 Tadiran은 TotalEnergies 계열, EVE Energy도 생산", "점유율 확대를 가정하지 않음"],
["시추용", f"고온전지 세계 2위, Innova 북미 팩 점유율 약 {p(ex('share_innova'),0)}", "북미 경쟁사 화재로 생긴 대체 수요는 경쟁사 복귀 때 줄 수 있음 [N16]", "2028년 이후 성장률 둔화"],
["군용", "1993년부터 국내 납품, 소수 업체만 공급", "해외는 Saft가 주요 경쟁사 [D1]", "계약이 확인된 인도 물량을 2027년에 반영"],
["원재료", f"리튬메탈 연 {n(ex('li_use'))}톤 전량 중국 수입", f"2~3년 안에 {n(ex('li_self'))}톤 자체생산 목표", "절감 효과는 강세 시나리오에만 반영"]], left=(0, 1, 2, 3), widths=["12%", "27%", "35%", "26%"])}
{src("한국IR협의회, 분기보고서, 이데일리 [K1][D1][N16]. 점유율은 외부 기관 추정")}
</div>"""

# ------------------------------------------------------------------ 3. 최근 실적과 기존 사업
noi = [("금융자산 평가손익", hs("no_val")), ("외환손익", hs("no_fx")), ("화재손실", hs("no_fire")), ("금융자산 실현손익", hs("no_real")), ("순이자", hs("no_int")), ("기타", hs("no_oth"))]
sgar = lambda i: q_("q_gpm", i) - q_("q_opm", i)
sga3 = hs("i_sga") / hs("i_revenue")
b = lambda k, c="C": hs("b_" + k, c)
page3 = f"""<div class="page"><h2>최근 실적과 기존 사업의 성장</h2>
<h3>1~9월 매출 증가율 {p(R9G)} 가운데 기존 사업의 고정환율 성장은 {by('gd_org')*100:.1f}%포인트</h3>
<p>나머지는 환율 {by('gd_fx')*100:.1f}%포인트와 Innova 인수 {by('gd_inn')*100:.1f}%포인트다. 기존 사업 기여분에는 판매량뿐 아니라 판가와 제품 구성의 변화가 함께 들어 있다. 회사가 판매량을 공시하지 않아 더 나누지 않았다. 인수 효과는 4분기부터 사라지고 환율 효과는 2027년에 반대로 바뀌므로, 앞으로의 성장률은 기존 사업의 고정환율 성장률 {p(by('cc_all'))}에서 출발해야 한다.</p>
{table(["억원"] + QL, [["매출"] + [n(q_("q_rev", i)) for i in range(4, 11)], ["증가율 (전년 동기)"] + [p(q_("q_yoy", i)) for i in range(4, 11)], ["영업이익"] + [n(q_("q_op", i)) for i in range(4, 11)], ["영업이익률"] + [p(q_("q_opm", i)) for i in range(4, 11)], ["순이익"] + [n(q_("q_ni", i)) for i in range(4, 11)], ["원달러 평균 (원)"] + [n(q_("q_fx", i)) for i in range(4, 11)]], {0: "b", 2: "b"})}
{src(f"S&P Global, 분기보고서, 한국은행, X-Rates [S1][D1][M3][M4]. 2Q26에는 임원 퇴직금 약 {n(am('severance'))}억원 포함 [N7]")}
<div class="two"><div>{cap("매출총이익률과 판관비율")}{C.lines(QL, [[q_("q_gpm", i) for i in range(4, 11)], [sgar(i) for i in range(4, 11)]], ["매출총이익률", "판관비율"])}{src("S&P Global, 분기보고서 [S1][D1]")}</div>
<div><h3>영업이익률 {p(q_('q_opm',10),0)}는 낮은 판관비의 도움이 컸다</h3><p>매출총이익률은 1분기 {p(q_('q_gpm',8))}에서 3분기 {p(q_('q_gpm',10))}로 두 분기 연속 내렸다. 영업이익률이 1분기 {p(q_('q_opm',8))}보다 높은 것은 판관비율이 {p(sgar(8))}에서 {p(sga3)}로 떨어졌기 때문이다. 매출총이익률 하락에는 환율과 열전지 비중 확대가 작용한 것으로 해석한다. 판관비가 1분기 수준으로 돌아가면 영업이익률은 {p(q_('q_gpm',10) - sgar(8))}가 된다.</p></div></div>
<div class="two"><div>{cap("3Q26 영업외손익", f"억원, 합계 {hs('no_sum'):,.1f}")}{C.hbars(noi, hi=(0, 1), h=112)}{src("분기보고서 연결 주석 30, 31 [D1]")}</div>
<div><h3>순이익 급감은 환율의 영향이 컸던 것으로 추정</h3>
<p>3분기 순이익은 {n(hs('i_net_income'))}억원으로 {p(-hs('i_net_income','E'),0)} 줄었다. 공시로 확인되는 것은 금융자산 평가손익 {C.n0(hs('no_val'))}억원과 외환손익 {C.n0(hs('no_fx'))}억원이며, 평가손실의 통화별 내역은 공시되지 않는다. 2025년 말 달러 순자산 {n(hs('usd_net'),0)}백만 달러가 유지됐다고 보면 분기 중 환율 하락({n(raw('fx','usd_jun'))}원에서 {n(raw('fx','usd_sep'))}원)에 따른 손실은 약 {n(-hs('fx_est'))}억원으로 두 항목의 합계 {n(-hs('fx_act'))}억원과 비슷하다. [D5][M8][M9]</p></div></div>
<p>환율이 주된 요인이었을 가능성이 높지만 금리나 운용상품 가격의 영향도 섞였을 수 있어, 평가손실 전체를 환율 탓으로 보지는 않는다. 일회성 여부는 4분기 말 환율과 달러 자산 잔액을 확인하고 판단한다. 9월 말 이후 {DAY}까지 환율은 {p(1 - SPOT/raw('fx','usd_sep'))} 더 내렸다.</p>
<h3>재고와 선급금은 4분기에 확인할 항목</h3>
{table(["억원", "2025년 말", "2026년 9월 말", "증감", "2026년 말 추정", "추정 방법"], [["매출채권", n(b('receivables','D')), n(b('receivables')), n(b('receivables','E')), n(X('NWC','ar',2)), f"매출의 {am('dso'):.0f}일분"], ["재고자산", n(b('inventory','D')), n(b('inventory')), n(b('inventory','E')), n(X('NWC','inv',2)), f"매출원가의 {am('dio'):.0f}일분"], ["선급금", n(b('advances','D')), n(b('advances')), n(b('advances','E')), n(X('NWC','adv',2)), f"매출원가의 {am('dadv'):.0f}일분. 2025년에도 연말에 정산"], ["매입채무", n(b('payables','D')), n(b('payables')), n(b('payables','E')), n(X('NWC','ap',2)), f"매출원가의 {am('dpo'):.0f}일분"], ["순운전자본", n(X('NWC','nwc','F')), n(X('NWC','nwc')), n(X('NWC','nwc') - X('NWC','nwc','F')), n(X('NWC','nwc',2)), ""]], {4: "s"}, left=(0, 5), widths=["14%", "12%", "15%", "10%", "16%", "33%"])}
{src("분기보고서, 자체 추정 [D1]")}
</div>"""

# ------------------------------------------------------------------ 4. 추정과 외부 전망
cg = lambda k, j: X("Costs", k, j)
pct = lambda k, j: p(cg(k, j) / cg("arev", j))
biz = [("스마트미터", ["r_bobbin"], "g_bobbin"), ("고온전지", ["r_high_temp"], "g_high_temp"), ("앰플전지", ["r_ampoule"], "g_ampoule"), ("열전지", ["r_thermal"], "g_thermal"), ("Wound, EDLC, 운송 등", ["r_wound", "r_other", "r_service"], None), ("Innova (연결 조정 후)", ["inn", "elim"], "g_inn"), ("신사업", ["nb"], None)]
oth = [X("Revenue", g, j) for g in ("g_wound", "g_other", "g_service") for j in (3, 7)]
grow = lambda g: f"{gg(g)} → {gg(g, 7)}" if g else f"{min(oth)*100:.0f}~{max(oth)*100:.0f}%"
seg = lambda keys, j: sum(X("Revenue", k, j) for k in keys)
FXC = ("fx1240", "fx1290", "base", "fx1390", "fx1440")
fxl = [n(FX27 if k == "base" else cs(k, "D")) for k in FXC]
d26, dgr, dfxm = E(43, "D"), E(15, "G") - E(43, "D"), E(43, "F")
page4 = f"""<div class="page"><h2>실적 추정과 외부 전망</h2>
{cap("사업별 매출", "억원, 성장률은 고정환율 기준")}
{table(["", "2026E", "2027E", "2028E", "2029E", "2030E", "2031E", "성장률 2027 → 2031"], [[lab] + [n(seg(k, j)) for j in FY] + [grow(g) if lab != "신사업" else "목표 1년 지연"] for lab, k, g in biz] + [["합계"] + [n(X("Revenue", "rev", j)) for j in FY] + [""]], {7: "s"}, widths=["22%"] + ["10%"] * 6 + ["18%"])}
{src("자체 추정. 성장률은 작성자 가정이며 근거는 재무모델 Assumptions 시트에 기재")}
<div class="two"><div>{cap("기존 사업 비용 구조", "매출 대비, Innova와 신사업 제외")}
{table(["", "1~9월", "2027E", "2031E", "추정 방법"], [["재료비", pct('mat',0), pct('mat',3), pct('mat',7), f"{UM}가 달러 연동"], ["열전지 매입", pct('thc',0), pct('thc',3), pct('thc',7), f"열전지 매출의 {p(by('gr'),0)}"], ["인건비", pct('lab',0), pct('lab',3), pct('lab',7), f"임금 {p(am('wage'),0)}, 인원 증가"], ["외주비, 전력비", pct('var',0), pct('var',3), pct('var',7), "매출 비례"], ["수출비용, 경비", p((cg('ex',0)+cg('fix',0))/cg('arev',0)), p((cg('ex',3)+cg('fix',3))/cg('arev',3)), p((cg('ex',7)+cg('fix',7))/cg('arev',7)), "물가 일부 연동"], ["상각 전 이익률", p(cg('aem',0)), p(cg('aem',3)), p(cg('aem',7)), ""]], {5: "s"}, left=(0, 4), widths=["27%", "14%", "14%", "14%", "31%"])}
{src("분기보고서 연결 주석 28, 29, 자체 추정 [D1]. 1~9월에 일회성 퇴직금 포함")}</div>
<div>{cap("환율별 주당 가치", "원, 다른 가정은 유지")}{C.columns([x + "원" for x in fxl], [[cs(k) for k in FXC]], None, h=112, ref=PRICE, ref_label=f"기준주가 {n(PRICE)}원", hi=2)}{src("자체 추정. 재료비의 달러 연동 비율은 2025년 말 매입채무의 달러 비중을 쓴 대용치 [D5]. " + f"50%면 {h2(cs('um50'))}원, 90%면 {h2(cs('um90'))}원")}</div></div>
<h3>삼성증권보다 2027년 영업이익을 {n(-E(16,'G'))}억원 낮게 본다</h3>
<div class="two"><div style="flex:1.45">{table(["2027E 매출, 억원", "삼성증권", "자체", "차이", "삼성 성장률", "자체 성장률"], [[lab, n(E(r,'E')), n(E(r,'F')), n(E(r,'F') - E(r,'E')), p(E(r,'G')), p(E(r,'H'))] for lab, r in (("스마트그리드용", 32), ("오일앤가스용", 33), ("군수용", 34), ("기타", 35))] + [["합계", n(E(15,'E')), n(E(15,'F')), n(E(15,'G')), p(E(15,'E')/E(15,'C')-1), p(y27)]], {4: "s"}, widths=["25%", "14%", "12%", "12%", "18%", "19%"])}</div>
<div>{table(["2027E 영업이익, 억원", ""], [["삼성증권", n(E(16,'E'))], ["매출 차이", n(E(49,'C'))], ["매출총이익률 차이", n(E(50,'C'))], ["판관비율 차이", n(E(51,'C'))], ["자체 추정", n(E(16,'F'))]], {4: "s"})}</div></div>
{src("삼성증권(11월 13일) 보고서 원문, 자체 추정 [K2]. 1~9월 실적이 사업군별로 일치함을 확인한 뒤 비교. 영업이익 분해는 십억원 단위 반올림으로 1억원 안팎의 오차가 있음")}
<p>원문으로 확인되는 가장 큰 차이는 성장률이다. 삼성증권은 스마트그리드용 매출이 {p(E(32,'G'),0)} 늘 것으로 보지만, 1~9월 고정환율 성장률은 {p(by('cc_bobbin'),0)}에 그쳤다. 이 보고서의 계산으로는 매출 차이 {n(-E(15,'G'))}억원 가운데 {n(-d26)}억원이 4분기 추정에서, {n(-dgr)}억원이 2027년 성장률에서 나오며 뒤의 금액 중 {n(-dfxm)}억원은 자체 모델이 반영한 환율 하락분이다. 삼성증권 보고서에는 환율과 비용 세부 가정이 없어 더 나누지 않았다.</p>
<p>목표주가 {n(ex('sam_tp'))}원과의 차이 중 약 {h2(-E(56,'C'))}원은 EPS, 나머지는 평가방법에서 생긴다. 삼성증권은 2차전지 기업 평균 P/E를 절반 할인한 {ex('sam_pe')}배를 적용했고 2027년 유형자산 투자를 {n(sam('capex'))}억원으로 추정했다. 자체 모델은 증설을 포함해 {n(X('CAPEX_DA','tot',3))}억원을 반영한다.</p>
{table(["외부 전망, 억원, 원", "작성일", "2026E 매출", "영업이익", "2027E 매출", "영업이익", "EPS"], [["회사 가이던스", "11월 13일", GR_, GO_, "", "", ""], ["삼성증권", "11월 13일", *[n(E(6,c)) for c in "DEFGH"]], ["IBK투자증권", "7월 22일", *[n(E(8,c)) for c in "DEFGH"]], ["한국경제 집계 컨센서스", "8월 28일", *[n(E(9,c)) for c in "DEFG"], ""], ["자체 추정", DAY, *[n(E(11,c)) for c in "DEFGH"]], ["삼성증권 대비", "", *[sg(E(r,'D')/E(r,'C')-1) for r in (15, 16)], *[sg(E(r,'H')) for r in (15, 16, 18)]]], {4: "s"}, widths=["25%", "13%", "15%", "13%", "13%", "11%", "10%"])}
{src("디일렉, 삼성증권, IBK투자증권, 한국경제 [N2][K2][N14][N9]. IBK와 8월 컨센서스는 3분기 실적과 환율 하락 이전 수치")}
</div>"""

# ------------------------------------------------------------------ 5. 증설과 DCF
D = lambda k, j=0: X("DCF", k, j)
K = lambda k, j: X("CAPEX_DA", k, j)
SENS = M["SENS"]
F1 = (1, 3, 4, 5, 6, 7)
sens = []
for i in range(1, 6):
    sens.append([p(v("Cases", f"B{SENS + i}"), 2)] + [(f"<b>{n(v('Cases', f'{c}{SENS + i}'))}</b>" if i == 3 and c == "E" else n(v("Cases", f"{c}{SENS + i}"))) for c in "CDEFG"])
page5 = f"""<div class="page"><h2>증설 투자와 DCF</h2>
<div class="two"><div>{cap("2031E 신사업 매출과 주당 가치", "원")}{C.breakeven((0, cs('nb0')), (NBASE, cs('base')), cs('noexp'), EVEN, h=126)}{src("자체 추정. 두 선이 만나는 점이 증분 NPV가 0인 매출. 이익률과 투자 시점은 기본 추정과 같다는 조건")}</div>
<div><h3>신사업 매출이 기본 추정의 {EVEN/NBASE:.1f}배가 되어야 투자비를 회수</h3><p>기업가치 제고 계획의 2030년 신규사업 비중 {p(ex('tgt_new'),0)}는 {n(ex('tgt_rev30')*ex('tgt_new'))}억원이고[D4], IR 목표는 드론용 전지와 커패시터를 합쳐 {n(ex('drone_tgt') + ex('cap_tgt'))}억원이다[N2]. 두 목표의 차이가 크고 계약이 확인되지 않아 공시 목표를 1년 늦게 달성하는 것을 기본으로 둔다. 회사가 이익률을 제시하지 않아 2031년 상각 전 이익률 {p(X('Costs','ne',7)/X('Revenue','nb',7),0)}를 가정했고, {p(v('NewBiz','B38'),0)}면 필요한 매출은 {ten(v('NewBiz','C38'))}억원으로 올라간다. 기본 추정에서 증설은 주당 가치를 약 {ten(cs('noexp') - cs('base'))}원 낮춘다.</p></div></div>
<p>{DAY} 이전에 쓴 돈은 매몰원가로 보고 두 경우에 똑같이 반영했다. 증설 집행액은 공시되지 않으므로 1~9월은 0, 4분기는 {n(am('exp_4q26'))}억원으로 가정했다. 1~9월 유형자산 취득액 {n(v('NewBiz','C11'))}억원이 모두 증설분이었다면 적정가치는 {h2(cs('done_max'))}원, 4분기 집행이 없었다면 {h2(cs('exp4_0'))}원이다. [D1]</p>
{cap("잉여현금흐름 (FCFF)", "억원")}
{table(["", "4Q26E", "2027E", "2028E", "2029E", "2030E", "2031E"], [[lab] + [n(D(k, j)) for j in F1] for lab, k in (("영업이익", "ebit"), (f"세금 ({p(am('tax'),0)})", "tax"), ("상각비", "da"))] + [["유지보수 등 CAPEX"] + [n(-(K('tot', j) - K('exp', j))) for j in F1], ["증설 CAPEX"] + [n(-K('exp', j)) for j in F1], ["순운전자본 변동"] + [n(D('dn', j)) for j in F1], ["FCFF (4Q26은 분기 전체)"] + [n(D('fcff', j)) for j in F1], [f"{DAY} 이전분, 순금융자산에 이월", n(-D('before', 1))] + ["-"] * 5, ["할인 대상 FCFF"] + [n(D('cf', j)) for j in F1], ["할인기간 (년)"] + [f"{D('n', j):.2f}" for j in F1], ["현재가치"] + [n(D('pv', j)) for j in F1]], {6: "b", 8: "s", 10: "b"}, widths=["34%"] + ["11%"] * 6)}
{src(f"자체 추정. 4분기 {n(D('d1') + D('d2'))}일 중 평가기준일 이후 {n(D('d2'))}일분만 할인. 현금흐름이 각 기간의 중간에 생긴다고 보고 할인(mid-year convention)")}
<div class="two"><div>{cap("영업가치에서 주주가치까지", "주당은 자기주식 차감 주식수 기준")}
{table(["", "억원", "주당 (원)"], [[lab, n(x), n(x / (SH / 10000))] for lab, x in (("추정기간 현재가치", D('spv')), ("영구가치 현재가치", D('ptv')), ("영업가치", D('ev')), ("금융자산, 9월 말", D('fin')), (f"{DAY}까지 현금흐름과 이자", D('roll')), ("달러 금융자산 환율 변동", D('rev')), ("리스부채", D('ls')), ("순확정급여부채 (세후)", D('pn')), ("주주가치", D('eq')))], {2: "s", 8: "s"})}
{src("분기보고서, 사업보고서, 자체 추정 [D1][D5]. 차입금 없음")}</div>
<div>{cap("할인율")}
{table(["", "값", "근거"], [["무위험수익률", p(wa('rf'), 2), "국고채 10년 [M5]"], ["베타", f"{wa('badj'):.2f}", f"5년 {wa('braw'):.2f}를 1 쪽으로 조정 [S3]"], ["시장위험프리미엄", p(wa('mrp'), 2), "한국공인회계사회 [M6]"], ["WACC", p(WACC, 2), "차입이 없어 자기자본비용과 같음"]], {3: "s"}, left=(0, 2), widths=["33%", "16%", "51%"])}
{cap("WACC와 영구성장률에 따른 가치", "원")}
{table([""] + [p(v('Cases', f'{c}{SENS}')) for c in "CDEFG"], sens)}
</div></div>
<p style="margin-top:3pt">영구가치는 2032년 세후 영업이익에서 재투자 {p(D('rr'),0)}(성장률 {p(am('tg'),0)} ÷ 신규투자 수익률 {p(am('ronic'),0)})를 뺀 현금흐름으로 계산했다. 이 현금흐름은 2032년 중간에 생기므로 영구가치 산정시점은 2031년 중간이고 할인계수도 2031년과 같다. 연말 기준이면 {h2(osn('eoy'))}원이다. 영구가치 비중은 {p(D('tvs'),0)}다. 영구구간 이익률이 {-osp('tm')*100:.0f}%포인트 낮아지면 {h2(osn('tm'))}원, 신규투자 수익률을 WACC로 낮추면 {h2(osn('ronic_w'))}원이다.</p>
</div>"""

# ------------------------------------------------------------------ 6. 상대가치, 시나리오, 의견 기준
cp = lambda r, c: v("Comps", f"{c}{r}")
ff = [(cp(r, "B"), cp(r, "C"), cp(r, "F"), cp(r, "E")) for r in range(24, 29)]
S3 = ("bear", "base", "bull")
page6 = f"""<div class="page"><h2>상대가치, 시나리오, 의견 기준</h2>
{cap("평가방법별 주당 가치", "원")}{C.football(ff, PRICE, VAL)}
{src("자체 추정, StockAnalysis, SEC [P1][P2][P3][P4]. 비교기업은 EnerSys, EVE Energy, Maxell이며 주가는 12월 18~22일 기준")}
<p>비교기업 EV/EBITDA 중앙값 {cp(10,'O'):.1f}배를 적용하면 {h2(cp(26,'E'))}원으로 DCF와 비슷하다. 비츠로셀의 영업이익률 {p(cp(11,'L'),0)}는 비교기업 중앙값 {p(cp(10,'L'),0)}를 크게 웃돌지만, 앞으로 2년은 증설로 FCFF가 이익을 밑돌아 높은 배수를 주기 어렵다. EnerSys의 Ultralife 인수 배수 {cp(19,'H'):.1f}배에는 경영권 프리미엄 {p(cp(19,'I'),0)}가 들어 있어 소수지분 가치에는 쓰지 않았다.</p>
<div class="two"><div>{cap("시나리오")}
{table(["", "약세", "기본", "강세"], [["원달러 환율, 2027년 이후 (원)"] + [fxt(c) for c in S3], ["스마트미터 성장률, 2027E"] + [p(X('Revenue','g_bobbin',3,c),0) for c in S3], ["고온전지 성장률, 2027E"] + [p(X('Revenue','g_high_temp',3,c),0) for c in S3], ["신사업 매출, 2031E (억원)"] + [n(X('Revenue','nb',7,c)) for c in S3], ["영업이익, 2027E (억원)"] + [n(X('Costs','ebit',3,c)) for c in S3], ["영업이익, 2031E (억원)"] + [n(X('Costs','ebit',7,c)) for c in S3], ["주당 가치 (원)"] + [n(x) for x in (BEAR, VAL, BULL)], ["기준주가 대비"] + [sg(x / PRICE - 1) for x in (BEAR, VAL, BULL)]], {6: "s"}, widths=["46%", "18%", "18%", "18%"])}
{src("자체 추정. 각 시나리오는 모델 전체를 다시 계산한 결과")}</div>
<div>{cap("3년 보유 시 연 수익률", "2029년 12월 매도")}
{table(["매도 P/E", "약세", "기본", "강세"], [[f"{m}배"] + [p(irr(m, c)) for c in "GFH"] for m in (10, 12, 15, 18)])}
{src("자체 추정. 기준주가 매수, 매년 4월 배당 수령, 날짜별 현금흐름으로 계산. 세금과 거래비용 제외")}
<p>기본 추정에서 자기자본비용만큼 벌려면 3년 뒤에도 P/E가 18배를 넘어야 한다.</p></div></div>
<h3>투자의견 기준과 재검토 촉매</h3>
<p>의견은 재산정한 적정가치가 주가보다 15% 이상 높으면 긍정, 15% 이상 낮으면 부정으로 바꾼다. 아래 촉매가 생기면 의견을 바로 바꾸지 않고 해당 가정을 고쳐 가치를 다시 계산한다. 경계값은 기준주가 {n(PRICE)}원에서 그 가정 하나만 바뀔 때 의견이 달라지는 수준이다.</p>
{table(["촉매", "다시 볼 가정", "현재 가정", "긍정 경계", "부정 경계"], [["신사업 공급계약의 규모와 이익률", "2031E 신사업 매출", f"{n(NBASE)}억원", f"{ten(rt('nb','G'))}억원", f"{ten(rt('nb','I'))}억원"], ["원달러 환율과 달러 매입 비중", "2027년 이후 환율", f"{fxt()}원", f"{ten(rt('fx','G'))}원", f"{ten(rt('fx','I'))}원"], ["매출총이익률과 판관비율", "기존 사업 이익률", p(cg('aem',3)), f"{rt('margin','G')*100:+.1f}%p", f"{rt('margin','I')*100:+.1f}%p"]], left=(0, 1), widths=["34%", "24%", "14%", "14%", "14%"])}
{src("자체 추정. 기존 사업 이익률은 2027E 상각 전 기준이며 경계값은 모든 연도에 같은 폭으로 바뀔 때. 재무모델 Cases 시트에서 계산")}
<h3>리스크와 가치 영향</h3>
{table(["리스크", "가치 영향", "확인할 내용"], [
["원화 강세", f"50원 하락마다 약 {ten(imp('fx50'))}원 감소", "환헤지 파생상품이 없음. 판가 조정 조건"],
["신사업 매출 지연", f"투자 후 매출이 없으면 {h2(cs('nb0'))}원", f"2028년 이후 투자 {n(sum(K('exp', j) for j in range(4, 8)))}억원은 수주에 따라 조정할 여지"],
["Itron 손해배상 소송", f"청구액 전액 부담 시 {n(cs('base') - osn('itron'))}원 감소", "1심 진행 중 [N3]"],
["공장 화재 재발", f"연 {p(osp('fire'),0)} 확률로 1년 이익을 잃는다고 보면 {n(round(cs('base') - osn('fire'), -1))}원 감소", "8월 창고 화재 후 이틀 만에 조업 재개 [N12]"]], left=(0, 1, 2), widths=["19%", "42%", "39%"])}
{src("자체 추정. 소송과 화재는 확률의 근거가 약해 적정가치에 넣지 않고 따로 표시")}
</div>"""

# ------------------------------------------------------------------ 부록
appx = f"""<div class="page"><h2>부록 1. 요약 재무와 주요 가정</h2>
{cap("요약 재무", "억원, 원")}
{table([""] + YR, [row("매출", "Costs", "rev", n), row("매출원가", "Costs", "cogs", n), row("판매비와관리비", "Costs", "sga", n), row("영업이익", "Costs", "ebit", n), row("EBITDA", "Costs", "ebitda", n), row("순이익", "Costs", "ni", n), ["EPS, 공시 (가중평균)", n(X('Costs','eps','E')), n(X('Costs','eps','F'))] + [""] * 6, row("EPS, 자기주식 차감 주식수", "Costs", "epsr", n), ["주당 배당금", "", ""] + [n(X('Costs','dps',j)) for j in FY], row("자본총계", "Costs", "eq", n), row("CAPEX", "CAPEX_DA", "tot", n), row("상각비", "CAPEX_DA", "da", n), ["순운전자본", "", n(X('NWC','nwc','F'))] + [n(X('NWC','nwc',j)) for j in FY], ["순금융자산 (기말)", "", ""] + [n(D('bal', j)) for j in FY], row("매출원가율", "Costs", "cr", p), row("영업이익률", "Costs", "opm", p), row("ROE", "Costs", "roe", p), ["ROIC", "", "", ""] + [p(K('roic', j)) for j in range(3, 8)]], {0: "b", 3: "b"}, est=3, widths=["25.6%"] + ["9.3%"] * 8)}
{src(f"S&P Global, 분기보고서, 사업보고서, 자체 추정 [S1][S2][D1][D5]. 2026E는 1~9월 실적과 4분기 추정의 합. 자기주식 차감 주식수는 {n(SH,1)}만주(발행 {n(SHI,1)}만주)이며 과거 EPS를 이 수로 환산한 값은 공시 EPS와 다른 비교용 수치")}
{cap("가정의 성격 구분")}
{table(["구분", "항목", "값", "근거"], [
["공시", "수출 비중, 비용의 성격별 분류, 자산별 상각", "", "2026년 3분기 분기보고서 [D1]"],
["공시", "달러 자산과 부채, 환율 10% 변동 영향", f"{n(by('fx10'))}억원", "2025년 사업보고서 [D5]"],
["공시", "배당성향", p(am('payout'), 0) + " 이상", "2026~2028년 연결 순이익 기준 [D3]"],
["외부 자료", "수출 중 달러 거래 비중", p(am('usd_share'), 0), f"한국IR협의회. 외화 매출채권의 달러 비중 {p(by('ar_usd'),0)}와 비슷 [K1]"],
["회사 계획", "증설 투자", f"{n(PLAN)}억원", "언론 보도. 별도 시설투자 공시는 확인하지 못함 [N1]"],
["공시 대용치", "재료비의 달러 연동", UM, "2025년 말 매입채무의 달러 비중. 재료비 통화는 비공시"],
["작성자 가정", "원달러 환율, 2027년 이후", f"{fxt()}원", f"{DAY} {n(SPOT,1)}원 유지. 연도별 입력 가능 [M2]"],
["작성자 가정", "4Q26 증설 집행액, 1~9월 기집행액", f"{n(am('exp_4q26'))}억원, {am('exp_done'):.0f}", "집행액 비공시. 5쪽에 민감도 표시"],
["작성자 가정", "제품별 성장률, 신사업 매출과 이익률", "", "4쪽과 5쪽. 회사 목표를 그대로 쓰지 않음"],
["작성자 가정", "임금 상승률, 인원 탄력성, 고정비", f"{p(am('wage'),0)}, {am('labor_el')}배, {p(am('cpi'),0)}", f"2025년 1~9월 영업이익 재현 오차 {p(by('back_err'))}"],
["작성자 가정", "영구성장률, 신규투자 수익률", f"{p(am('tg'),0)}, {p(am('ronic'),0)}", f"2031년 추정 ROIC {p(K('roic',7),0)}보다 낮은 수익률 적용"]], left=(0, 1, 3), widths=["12%", "33%", "15%", "40%"])}
{src("값과 계산 근거는 재무모델 Assumptions, Base_Year 시트에 기재")}
</div>
<div class="page"><h2>부록 2. 자료의 한계와 출처</h2>
<p>회사는 제품별 영업이익률, 판매량, 원재료 매입 통화, 가동률, 증설 집행액과 이익률을 공시하지 않는다. 이 보고서는 공시된 비용 총액과 비중으로 추정했고, 제품 구성이 이익률에 주는 영향은 열전지처럼 공시로 확인되는 부분만 반영했다. 3분기 말 통화별 자산 잔액도 공시되지 않아 2025년 말 수치를 썼다.</p>
<p>연간 실적과 비교기업 지표 일부는 S&P Global 집계를 사용했다. 원캐나다달러 평균은 공시된 무형자산 상각액에서 역산했다. 삼성증권과 IBK투자증권 추정은 보고서 원문에서 확인했으며, 어느 한 증권사의 전망도 시장 전체의 의견을 뜻하지 않는다.</p>
SOURCES
<p style="margin-top:5pt">취업 포트폴리오용 개인 분석이며 투자 권유가 아니다. 자료 정리, 계산 코드와 문장 초안 작성에 AI 도구를 사용했고, 계산은 Excel 수식과 별도 Python 계산을 대조했다.</p>
</div>"""


def sources(ids):
    k_ = lambda s: ("DKSMNPR".index(s[0]), int(s[1:]))
    rows = [[f"[{i}]", SRC[i][1], SRC[i][2], str(SRC[i][3] or "")[:10]] for i in sorted(ids, key=k_)]
    return '<div class="ref">' + table(["번호", "제공자", "자료", "날짜"], rows, left=(0, 1, 2, 3), widths=["8%", "28%", "50%", "14%"]) + "</div>"


CSS += ".ref table { font-size: 8pt; line-height: 1.3; } .ref td { padding: 1.45pt 3pt; }"

# ------------------------------------------------------------------ 실적 업데이트
q2 = lambda k: q_(k, 9)
CONS = {"매출": "cons_rev", "영업이익": "cons_op", "순이익": "cons_ni"}
ru = []
for lab, k, qk in (("매출", "revenue", "q_rev"), ("매출총이익", "gross_profit", None), ("영업이익", "operating_income", "q_op"), ("세전이익", "pretax", None), ("순이익", "net_income", "q_ni")):
    a2 = q2(qk) if qk else (q2("q_rev") - q2("q_cogs") if k == "gross_profit" else None)
    ru.append([lab, n(hs("i_" + k)), f"<b>{sg(ex(CONS[lab]))}</b>" if lab in CONS else "", n(hs("i_" + k, "D")), sg(hs("i_" + k, "E")), n(a2) if a2 else "", sg(hs("i_" + k) / a2 - 1) if a2 else "", n(hs("i_" + k, "F")), sg(hs("i_" + k, "H"))])
dp = lambda a_, b_: f"{(a_ - b_) * 100:+.1f}%p"
g9 = lambda c: hs('i_gross_profit', c) / hs('i_revenue', c)
ru.insert(2, ["매출총이익률", p(q_("q_gpm", 10)), "", p(q_("q_gpm", 6)), dp(q_("q_gpm", 10), q_("q_gpm", 6)), p(q2("q_gpm")), dp(q_("q_gpm", 10), q2("q_gpm")), p(g9("F")), dp(g9("F"), g9("G"))])
ru.insert(4, ["영업이익률", p(hs("i_opm")), "", p(hs("i_opm", "D")), dp(hs("i_opm"), hs("i_opm", "D")), p(q2("q_opm")), dp(hs("i_opm"), q2("q_opm")), p(hs("i_opm", "F")), dp(hs("i_opm", "F"), hs("i_opm", "G"))])
r4, o4 = X("Revenue", "rev", 1), X("Costs", "ebit", 1)
r4p, o4p = q_("q_rev", 7), q_("q_op", 7)
s4r, s4o = sam("rev", "q4_2026"), sam("op", "q4_2026")
OLD = json.loads((ROOT / "data" / "previous.json").read_text(encoding="utf-8"))
chg = lambda lab, new, k, s: [lab, n(OLD[k]), n(new), sg(new / OLD[k] - 1), n(s), sg(new / s - 1)]
upd = f"""{top("실적 업데이트, 2026년 3분기")}
<div class="lead">3분기 실적은 시장 기대를 밑돌았고, 매출총이익률은 두 분기 연속 하락했다</div>{key}
{table(["억원", "3Q26", "컨센서스 대비", "3Q25", "전년 대비", "2Q26", "전 분기 대비", "1~9월", "전년 대비"], ru, {0: "b", 3: "b", 6: "b"}, widths=["14%", "9%", "14%", "9%", "11%", "9%", "13%", "10%", "11%"])}
{src(f"분기보고서, S&P Global, 삼성증권 [D1][S1][K2]. 컨센서스 대비는 삼성증권 11월 13일 보고서에 실린 당시 FnGuide 기준이며 같은 보고서에 커버 증권사는 {ex('cons_n')}곳으로 표시됨. 2Q26 영업이익에는 임원 퇴직금 약 {n(am('severance'))}억원 포함 [N7]")}
<div class="two"><div><h3>영업이익 {n(hs('i_operating_income'))}억원, 컨센서스 {n(ex('cons_opv'))}억원을 {p(-ex('cons_op'))} 하회</h3><p>1~9월 별도 매출은 고정환율로 {p(by('cc_all'))} 늘었지만 고온전지가 {p(by('cc_high'),0)} 성장한 반면 스마트미터는 {p(by('cc_bobbin'),0)}에 그쳤다. 매출총이익률은 1분기 {p(q_('q_gpm',8))}, 2분기 {p(q_('q_gpm',9))}, 3분기 {p(q_('q_gpm',10))}로 내려왔다. 영업이익률 {p(hs('i_opm'))}는 최근 7개 분기 중 가장 낮은 판관비율 {p(sga3)}의 도움이 컸다.</p></div>
<div><h3>순이익은 영업외손실로 {p(-ex('cons_ni'))} 하회</h3><p>금융자산 평가손익 {C.n0(hs('no_val'))}억원과 외환손익 {C.n0(hs('no_fx'))}억원이 영업외손익 {C.n0(hs('no_sum'))}억원의 대부분이다. 과거 달러 순자산으로 추정한 환율 손실과 규모가 비슷해 환율이 주된 요인이었을 가능성이 높지만, 평가손실의 통화별 내역은 공시되지 않는다. 일회성 여부는 4분기 말에 확인한다. [D1][D5]</p></div></div>
<div class="two"><div style="flex:1.22">{cap("추정치 변경", "억원, 원")}
{table(["", "12/16", "이번", "변화", "삼성증권", "차이"], [chg("2026E 매출", X('Revenue','rev',2), "rev26", sam("rev", "fy2026")), chg("2026E 영업이익", X('Costs','ebit',2), "op26", sam("op", "fy2026")), chg("2027E 매출", X('Revenue','rev',3), "rev27", sam("rev")), chg("2027E 영업이익", X('Costs','ebit',3), "op27", sam("op")), chg("2027E EPS", X('Costs','eps',3), "eps27", sam("eps")), ["적정가치, 목표주가", n(OLD["value"]), n(VAL), sg(VAL / OLD["value"] - 1), n(ex("sam_tp")), sg(VAL / ex("sam_tp") - 1)]], {5: "s"}, widths=["30%", "16%", "13%", "13%", "15%", "13%"])}
{src("자체 추정, 삼성증권 11월 13일 [K2]")}</div>
<div>{cap("4분기 전망", "억원")}
{table(["", "4Q25", "4Q26E", "전년 대비", "삼성증권"], [["매출", n(r4p), n(r4), sg(r4 / r4p - 1), n(s4r)], ["영업이익", n(o4p), n(o4), sg(o4 / o4p - 1), n(s4o)], ["영업이익률", p(o4p / r4p), p(o4 / r4), dp(o4 / r4, o4p / r4p), p(s4o / s4r)]])}
{src("자체 추정, S&P Global, 삼성증권 [S1][K2]")}</div></div>
<p>2027년 추정치 하향은 원달러 가정을 {n(OLD['fx27'])}원에서 {n(FX27)}원으로 낮춘 영향이 가장 크다. 4분기 평균 환율도 {n(raw('fx','usd_4q26'))}원으로 전년보다 {p(1 - raw('fx','usd_4q26')/raw('fx','usd_4q25'),0)} 낮아 영업이익은 {p(o4 / o4p - 1)} 증가에 그칠 전망이다. 2026년 매출 {n(X('Revenue','rev',2))}억원과 영업이익 {n(X('Costs','ebit',2))}억원은 회사 목표 {GR_}억원과 {GO_}억원을 밑돈다. [N2][M4]</p>
<p>삼성증권과는 4분기 이익률 전망이 비슷하고 매출 전망이 {p(1 - r4 / s4r, 0)} 다르다. 2027년에는 차이가 매출 {p(-E(15,'H'))}, 영업이익 {p(-E(16,'H'))}로 벌어진다. 삼성증권은 전 사업군에서 {p(min(E(r,'G') for r in range(32, 36)))} 이상 성장을 예상하지만, 이 보고서는 스마트미터의 낮은 성장과 환율 하락을 반영했다. 삼성증권 보고서에는 환율 가정이 없다. [K2]</p>
<h3>4분기 실적에서 확인할 지표</h3>
{table(["지표", "추정", "확인할 점"], [["매출총이익률", p(1 - X('Costs','cr',1)), f"3분기 {p(q_('q_gpm',10))}에서 더 내려가는지. 기존 사업 이익률 2%포인트마다 주당 약 {ten(cs('m_up') - cs('base'))}원"], ["판관비", f"{n(X('Costs','sga',1))}억원", f"3분기 {n(hs('i_sga'))}억원의 낮은 수준이 이어지는지"], ["재고와 선급금", f"{n(X('NWC','inv',2) + X('NWC','adv',2))}억원", f"9월 말 {n(b('inventory') + b('advances'))}억원. 선급금이 연말에 정산되는지"], ["신사업 공급계약", "확인된 계약 없음", f"2031년 매출 {ten(EVEN)}억원(증분 NPV 기준 손익분기)을 뒷받침하는 규모인지"]], left=(0, 1, 2), widths=["16%", "17%", "67%"])}
<div class="src">자체 추정. 출처 번호는 링크로 연결되며 목록은 기업분석 보고서 부록 2에 있음. 취업 포트폴리오용 개인 분석이며 투자 권유가 아님</div>
"""

if __name__ == "__main__":
    body = page1 + page2 + page3 + page4 + page5 + page6 + appx
    ids = set(re.findall(r"\[([DSMNPRK]\d+)\]", body + upd))
    doc(body.replace("SOURCES", sources(ids)), "기업분석", ROOT / "reports" / "Vitzrocell_Equity_Research.pdf", "비츠로셀 기업분석", 8)
    doc(upd, "2026년 3분기 실적 업데이트", ROOT / "reports" / "Vitzrocell_Earnings_Update.pdf", "비츠로셀 2026년 3분기 실적 업데이트", 1)
