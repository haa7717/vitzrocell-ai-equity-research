"""보고서용 SVG 차트.

좌표 단위는 pt이며 보고서에 같은 크기로 들어가므로 글자 크기가 그대로 인쇄 크기다.
버건디는 각 차트에서 읽어야 할 항목 하나에만 쓰고 나머지는 회색으로 둔다. 증감은 부호로, 실적과 비교 대상은 이름과 선 모양으로 구분한다.
"""
from html import escape

ACCENT, GRAY, LIGHT, INK, MUTED, RULE = "#713743", "#8F8A84", "#CFCAC4", "#292929", "#5E5A56", "#D9D5D1"
FONT, FS = "Noto Sans CJK KR, sans-serif", 7.9
HALF, FULL = 243, 507


def t(x, y, s, anchor="middle", color=INK, weight="normal", size=FS):
    return f'<text x="{x:.1f}" y="{y:.1f}" font-size="{size}" text-anchor="{anchor}" fill="{color}" font-weight="{weight}" font-family="{FONT}">{escape(str(s))}</text>'


def rect(x, y, w, h, c):
    return f'<rect x="{x:.1f}" y="{y:.1f}" width="{max(w, .1):.1f}" height="{max(h, .1):.1f}" fill="{c}"/>'


def line(x1, y1, x2, y2, c=RULE, w=.6, dash=""):
    d = f' stroke-dasharray="{dash}"' if dash else ""
    return f'<line x1="{x1:.1f}" y1="{y1:.1f}" x2="{x2:.1f}" y2="{y2:.1f}" stroke="{c}" stroke-width="{w}"{d}/>'


def svg(w, h, body):
    return f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {w} {h}" width="{w}pt" height="{h}pt">{"".join(body)}</svg>'


def width(s, size=FS):
    return sum(size if ord(c) > 255 else size * .56 for c in str(s))


n0 = lambda v: f"{v:,.0f}" if v >= 0 else f"-{abs(v):,.0f}"
p1 = lambda v: f"{v * 100:.1f}%"


def columns(labels, series, colors, names=None, w=HALF, h=112, fmt=n0, ref=None, ref_label="", hi=None):
    """묶은 세로 막대. ref는 점선 기준선, hi는 강조할 막대 번호."""
    k, slot = len(series), w / len(labels)
    top, bot = (24 if (names or ref) else 12), h - 13
    mx = max([max(s) for s in series] + ([ref] if ref else [])) * (1.02 if ref else 1.06)
    bw = min(34, slot * .74 / k)
    y = lambda v: bot - (bot - top) * v / mx
    out = []
    for i, lab in enumerate(labels):
        x0 = slot * i + slot / 2 - (bw * k + 2 * (k - 1)) / 2
        for j, s in enumerate(series):
            c = colors[j] if hi is None else (ACCENT if i == hi else LIGHT)
            x = x0 + j * (bw + 2)
            inside = ref is not None
            out += [rect(x, y(s[i]), bw, bot - y(s[i]), c), t(x + bw / 2, y(s[i]) + (18 if inside else -3), fmt(s[i]), color="#FFFFFF" if inside and c == ACCENT else INK)]
        out.append(t(slot * i + slot / 2, h - 3, lab, color=MUTED))
    out.append(line(0, bot, w, bot, GRAY))
    if ref:
        out += [line(0, y(ref), w, y(ref), INK, .9, "4 2.5"), t(0, y(ref) - 4, ref_label, "start", INK, "bold")]
    if names:
        x = 0
        for nme, c in zip(names, colors):
            out += [rect(x, 2, 7, 7, c), t(x + 10, 8.6, nme, "start", MUTED)]
            x += 22 + width(nme)
    return svg(w, h, out)


def lines(labels, series, names, w=HALF, h=134, lo=0, hi=.44):
    """첫 계열은 버건디 실선, 둘째 계열은 회색 점선. 이름은 선 오른쪽 위에 직접 표시."""
    top, bot = 14, h - 13
    step = (w - 34) / (len(labels) - 1)
    X = lambda i: 17 + step * i
    Y = lambda v: bot - (bot - top) * (v - lo) / (hi - lo)
    out = [line(0, bot, w, bot, GRAY)]
    for s, nme, c, dash in zip(series, names, (ACCENT, INK), ("", "3.5 2")):
        pts = " ".join(f"{X(i):.1f},{Y(v):.1f}" for i, v in enumerate(s))
        d = f' stroke-dasharray="{dash}"' if dash else ""
        out.append(f'<polyline points="{pts}" fill="none" stroke="{c}" stroke-width="1.5"{d}/>')
        for i, v in enumerate(s):
            out += [rect(X(i) - 1.7, Y(v) - 1.7, 3.4, 3.4, c), t(X(i), Y(v) - 6, p1(v))]
        out.append(t(0, Y(s[0]) - 19, nme, "start", c, "bold"))
    return svg(w, h, out + [t(X(i), h - 3, lab, color=MUTED) for i, lab in enumerate(labels)])


def waterfall(items, hi, w=FULL, h=112):
    """items: (이름, 값, 'total'|'delta'). hi는 강조할 항목 번호."""
    top, bot, run, pts = 14, h - 13, 0, []
    for nm, v, k in items:
        a, b = (0, v) if k == "total" else (run, run + v)
        run = b
        pts.append((nm, v, k, a, b))
    lo = min(min(p[3], p[4]) for p in pts if p[2] == "delta") * .72
    mx = max(max(p[3], p[4]) for p in pts)
    y = lambda v: bot - (bot - top) * (max(v, lo) - lo) / (mx - lo)
    slot, out = w / len(items), []
    for i, (nm, v, k, a, b) in enumerate(pts):
        x = slot * i + slot / 2 - 24
        c = INK if k == "total" else ACCENT if i == hi else GRAY
        out += [rect(x, y(max(a, b)), 48, y(min(a, b)) - y(max(a, b)), c), t(x + 24, y(max(a, b)) - 3.5, n0(v) if k == "total" else f"{v:+,.0f}", weight="bold")]
        if i < len(pts) - 1:
            out.append(line(x + 48, y(b), x + slot, y(b), GRAY))
        if k == "total":  # 0에서 시작하지 않는 막대라는 표시
            out.append(f'<path d="M{x - 2:.1f} {bot - 9:.1f} l13 -4 l13 4 l13 -4 l13 4" fill="none" stroke="#FFFFFF" stroke-width="2"/>')
        out.append(t(x + 24, h - 3, nm, color=MUTED))
    return svg(w, h, out + [line(0, bot, w, bot, GRAY)])


def hbars(items, hi, w=HALF, h=96, left=86):
    """0을 기준으로 양쪽으로 그리는 가로 막대. hi는 강조할 항목 번호."""
    mn, mx = min(0, min(v for _, v in items)), max(0, max(v for _, v in items))
    pad = 33
    sc = (w - left - 2 * pad) / (mx - mn)
    x0, row, out = left + pad - mn * sc, h / len(items), []
    for i, (nm, v) in enumerate(items):
        y = row * i + row / 2
        out += [t(0, y + 3, nm, "start"), rect(min(x0, x0 + v * sc), y - 4.5, abs(v) * sc, 9, ACCENT if i in hi else GRAY), t(x0 + v * sc + (3 if v >= 0 else -3), y + 3, f"{v:+,.1f}", "start" if v >= 0 else "end")]
    return svg(w, h, out + [line(x0, 0, x0, h, INK, .7)])


def breakeven(p0, p1_, flat, even, w=HALF, h=142):
    """p0, p1_: (매출, 주당 가치)로 정한 직선. flat: 증설 미실행 가치."""
    xmax = 1600
    top, bot = 10, h - 24
    (x1, y1), (x2, y2) = p0, p1_
    f = lambda x: y1 + (y2 - y1) * (x - x1) / (x2 - x1)
    lo, hi = y1 * .94, f(xmax)
    X = lambda x: 10 + (w - 22) * x / xmax
    Y = lambda v: bot - (bot - top) * (v - lo) / (hi - lo)
    out = [line(0, bot, w, bot, GRAY), line(X(0), Y(flat), X(xmax), Y(flat), INK, .9, "4 2.5"), line(X(0), Y(f(0)), X(xmax), Y(f(xmax)), ACCENT, 1.6)]
    out.append(t(X(0), Y(flat) - 4.5, f"증설 미실행 {n0(flat)}원", "start"))
    out.append(t(X(1130), Y(f(1430)) - 1, "증설 실행", "end", ACCENT, "bold"))
    for x, v, s, dy, b in ((0, y1, f"매출 없음 {n0(y1)}원", 12, 0), (x2, y2, f"기본 {n0(x2)}억원, {n0(y2)}원", 11, 0), (even, flat, f"{n0(even)}억원", 12, 1)):
        out += [rect(X(x) - 2.3, Y(v) - 2.3, 4.6, 4.6, INK if b else ACCENT), t(X(x) + 5, Y(v) + dy, s, "start", INK, "bold" if b else "normal")]
    out += [t(X(x), bot + 10, n0(x), color=MUTED) for x in (0, 400, 800, 1200, 1600)]
    return svg(w, h, out + [t(w / 2, h - 2, "2031E 신사업 매출 (억원)", color=MUTED)])


def football(items, price, value, w=FULL, h=124, left=168, lo=9000, hi=38000):
    """items: (이름, 하단, 상단, 중간)."""
    sx = lambda v: left + (w - left - 26) * (v - lo) / (hi - lo)
    top, row, out = 14, (h - 14) / len(items), []
    for i, (nm, a, b, m) in enumerate(items):
        y = top + row * i + row / 2
        out.append(t(0, y + 3, nm, "start"))
        if b - a < 1:
            out += [rect(sx(a) - 3, y - 3, 6, 6, INK), t(sx(a) - 7, y + 3, n0(a), "end")]
            continue
        out += [rect(sx(a), y - 5, sx(b) - sx(a), 10, ACCENT if i == 0 else LIGHT), t(sx(a) - 3, y + 3, n0(a), "end")]
        near = lambda q: -2 < sx(q) - sx(b) < 32
        # 기준주가 선과 겹치면 선 오른쪽에, 적정가치 선과 겹치면 막대 안쪽에 표시
        out.append(t(sx(b) - 3, y + 3, n0(b), "end") if near(value) else t((sx(price) if near(price) else sx(b)) + 4, y + 3, n0(b), "start"))
    out += [line(sx(price), 11, sx(price), h, INK, .9, "4 2.5"), t(sx(price) + 3, 8, f"기준주가 {n0(price)}원", "start", INK, "bold")]
    out += [line(sx(value), 11, sx(value), h, "#FFFFFF", 3), line(sx(value), 11, sx(value), h, INK, 1.2), t(sx(value) - 3, 8, f"적정가치 {n0(value)}원", "end", INK, "bold")]
    return svg(w, h, out)
