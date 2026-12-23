"""보고서용 SVG 차트. 색은 막대와 선에만 쓰고 글자는 회색과 검정만 쓴다."""
from html import escape

BLUE, ORANGE, GRAY, LIGHT, NAVY = "#257de0", "#f47230", "#8a94a3", "#c9d0d9", "#17365d"
INK, MUTED, RULE = "#1d2733", "#5d6875", "#d5dbe2"
FONT = "Noto Sans CJK KR, sans-serif"


def t(x, y, s, size=9, anchor="middle", color=INK, weight="normal"):
    return f'<text x="{x:.1f}" y="{y:.1f}" font-size="{size}" text-anchor="{anchor}" fill="{color}" font-weight="{weight}" font-family="{FONT}">{escape(str(s))}</text>'


def rect(x, y, w, h, c):
    return f'<rect x="{x:.1f}" y="{y:.1f}" width="{max(w, .1):.1f}" height="{max(h, .1):.1f}" fill="{c}"/>'


def line(x1, y1, x2, y2, c=RULE, w=1, dash=""):
    d = f' stroke-dasharray="{dash}"' if dash else ""
    return f'<line x1="{x1:.1f}" y1="{y1:.1f}" x2="{x2:.1f}" y2="{y2:.1f}" stroke="{c}" stroke-width="{w}"{d}/>'


def svg(w, h, body):
    return f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {w} {h}" width="100%">{"".join(body)}</svg>'


def n0(v):
    return f"{v:,.0f}" if v >= 0 else f"-{abs(v):,.0f}"


def p1(v):
    return f"{v * 100:.1f}%"


def legend(names, colors, x=0):
    out = []
    for nme, c in zip(names, colors):
        out += [rect(x, 2, 8, 8, c), t(x + 11, 10, nme, 8.5, "start", MUTED)]
        x += 11 + sum(9 if ord(ch) > 255 else 5 for ch in nme) + 12
    return out


def columns(labels, series, colors, names=None, w=360, h=165, fmt=n0, ref=None, ref_label="", est=0):
    """묶은 세로 막대. ref는 점선 기준선, est는 추정 구간의 막대 수(경계선 표시)."""
    k, slot = len(series), w / len(labels)
    top, bot = 26 if (names and k > 1) else 16, h - 18
    mx = max([max(x for x in s if x is not None) for s in series] + ([ref] if ref else [])) * 1.12
    bw = min(44 if ref else 34, slot * .78 / k)
    y = lambda v: bot - (bot - top) * v / mx
    out = []
    for i, lab in enumerate(labels):
        x0 = slot * i + slot / 2 - (bw * k + 2 * (k - 1)) / 2
        for j, s in enumerate(series):
            if s[i] is None:
                continue
            c = colors[j] if k > 1 or not isinstance(colors[0], (list, tuple)) else colors[0][i]
            x = x0 + j * (bw + 2)
            out += [rect(x, y(s[i]), bw, bot - y(s[i]), c), t(x + bw / 2, y(s[i]) + 12 if ref else y(s[i]) - 3.5, fmt(s[i]), 8.5, color="#ffffff" if ref and c == BLUE else INK)]
        out.append(t(slot * i + slot / 2, h - 5, lab, 8.5, color=MUTED))
    out.append(line(0, bot, w, bot, GRAY))
    if est:
        out.append(line(w - slot * est, top - 4, w - slot * est, bot, GRAY, .8, "2 2"))
    if ref:
        out += [line(0, y(ref), w, y(ref), INK, 1.1, "5 3"), t(0, y(ref) - 4, ref_label, 8.5, "start", INK, "bold")]
    if names and k > 1:
        out += legend(names, colors)
    return svg(w, h, out)


def stacked(labels, series, colors, names, w=360, h=170, est=0):
    top, bot = 28, h - 18
    tot = [sum(s[i] for s in series) for i in range(len(labels))]
    mx, slot, out = max(tot) * 1.1, w / len(labels), []
    bw = min(40, slot * .62)
    for i, lab in enumerate(labels):
        x, y = slot * i + slot / 2 - bw / 2, bot
        for s, c in zip(series, colors):
            hh = (bot - top) * s[i] / mx
            if s[i] <= 0:
                continue
            out.append(rect(x, y - hh, bw, hh - 1.5, c))
            if hh > 12:
                out.append(t(x + bw / 2, y - hh / 2 + 2.5, n0(s[i]), 8, color="#ffffff" if c in (BLUE, NAVY) else INK))
            y -= hh
        out += [t(x + bw / 2, y - 4, n0(tot[i]), 8.5, weight="bold"), t(slot * i + slot / 2, h - 5, lab, 8.5, color=MUTED)]
    out.append(line(0, bot, w, bot, GRAY))
    if est:
        out.append(line(w - slot * est, top - 4, w - slot * est, bot, GRAY, .8, "2 2"))
    return svg(w, h, out + legend(names, colors))


def lines(labels, series, colors, names, w=360, h=150, lo=0, hi=.45, fmt=p1, ends=True):
    top, bot, left, right = 24, h - 18, 4, w - 8
    step = (right - left - 40) / (len(labels) - 1)
    X = lambda i: left + 20 + step * i
    Y = lambda v: bot - (bot - top) * (v - lo) / (hi - lo)
    out = [line(0, bot, w, bot, GRAY)]
    for s, c in zip(series, colors):
        pts = " ".join(f"{X(i):.1f},{Y(v):.1f}" for i, v in enumerate(s))
        out.append(f'<polyline points="{pts}" fill="none" stroke="{c}" stroke-width="2"/>')
        for i, v in enumerate(s):
            out += [f'<circle cx="{X(i):.1f}" cy="{Y(v):.1f}" r="3" fill="{c}" stroke="#fff" stroke-width="1"/>', t(X(i), Y(v) - 7, fmt(v), 8.5)]
    out += [t(X(i), h - 5, lab, 8.5, color=MUTED) for i, lab in enumerate(labels)]
    return svg(w, h, out + legend(names, colors))


def waterfall(items, w=720, h=165, lo=0):
    """items: (이름, 값, 'total'|'delta')."""
    top, bot, run, pts = 20, h - 20, 0, []
    for nm, v, k in items:
        a, b = (lo, v) if k == "total" else (run, run + v)
        run = v if k == "total" else run + v
        pts.append((nm, v, k, a, b))
    mx = max(max(p[3], p[4]) for p in pts) * 1.03
    y = lambda v: bot - (bot - top) * (v - lo) / (mx - lo)
    slot, out = w / len(items), []
    for i, (nm, v, k, a, b) in enumerate(pts):
        x = slot * i + slot / 2 - 26
        c = GRAY if k == "total" else (BLUE if v >= 0 else ORANGE)
        out.append(rect(x, y(max(a, b)), 52, abs(y(a) - y(b)), c))
        out.append(t(x + 26, y(max(a, b)) - 4, n0(v) if k == "total" else ("+" if v >= 0 else "") + n0(v), 9.5, weight="bold"))
        if i < len(pts) - 1:
            out.append(line(x + 52, y(b), x + slot, y(b), GRAY, .8))
        out.append(t(x + 26, h - 6, nm, 9, color=MUTED))
    out.append(line(0, bot, w, bot, GRAY))
    return svg(w, h, out)


def hbars(items, w=360, h=150, left=128, fmt=lambda v: f"{v:+,.1f}"):
    """양수와 음수를 0 기준으로 그리는 가로 막대."""
    mn, mx = min(0, min(v for _, v in items)), max(0, max(v for _, v in items))
    pad = 38
    sc = (w - left - 2 * pad) / (mx - mn)
    x0 = left + pad - mn * sc
    row, out = h / len(items), []
    for i, (nm, v) in enumerate(items):
        y = row * i + row / 2
        x = x0 if v >= 0 else x0 + v * sc
        out += [t(0, y + 3, nm, 9, "start", INK), rect(x, y - 6, abs(v) * sc, 12, BLUE if v >= 0 else ORANGE)]
        out.append(t(x0 + v * sc + (4 if v >= 0 else -4), y + 3, fmt(v), 9, "start" if v >= 0 else "end", weight="bold"))
    out.append(line(x0, 0, x0, h, GRAY))
    return svg(w, h, out)


def breakeven(pts, flat, even, w=360, h=175, xmax=1600):
    """pts: (매출, 주당 가치) 두 점으로 정한 직선. flat: 증설 미실행 가치."""
    left, right, top, bot = 6, w - 10, 16, h - 30
    (x1, y1), (x2, y2) = pts
    f = lambda x: y1 + (y2 - y1) * (x - x1) / (x2 - x1)
    lo, hi = y1 * .93, f(xmax) * 1.01
    X = lambda x: left + 14 + (right - left - 28) * x / xmax
    Y = lambda v: bot - (bot - top) * (v - lo) / (hi - lo)
    out = [line(0, bot, w, bot, GRAY), line(X(0), Y(flat), X(xmax), Y(flat), GRAY, 1.6, "5 3"), line(X(0), Y(f(0)), X(xmax), Y(f(xmax)), BLUE, 2.2)]
    out += [t(X(0) + 2, Y(flat) - 5, f"증설 미실행 {n0(flat)}원", 8.5, "start", INK)]
    for x, v, s, a, dy in ((0, y1, f"매출 없음 {n0(y1)}원", "start", 13), (x2, y2, f"기본 {n0(x2)}억원, {n0(y2)}원", "start", 14), (even, flat, f"손익분기 {n0(even)}억원", "start", 15)):
        out += [f'<circle cx="{X(x):.1f}" cy="{Y(v):.1f}" r="4" fill="{ORANGE if x == even else BLUE}" stroke="#fff" stroke-width="1"/>', t(X(x) + 6, Y(v) + dy, s, 8.5, a, INK, "bold" if x == even else "normal")]
    out += [t(X(x), bot + 12, n0(x), 8.5, color=MUTED) for x in (0, 400, 800, 1200, 1600)]
    out.append(t(w / 2, h - 4, "2031E 신사업 매출 (억원)", 8.5, color=MUTED))
    return svg(w, h, out)


def football(items, price, value, w=720, h=150, left=196, lo=10000, hi=38000):
    """items: (이름, 하단, 상단, 중간)."""
    sx = lambda v: left + (w - left - 40) * (v - lo) / (hi - lo)
    top, row, out = 22, (h - 24) / len(items), []
    for i, (nm, a, b, m) in enumerate(items):
        y = top + row * i + row / 2
        out.append(t(0, y + 3, nm, 9.5, "start"))
        if b - a < 1:
            out += [f'<circle cx="{sx(a):.1f}" cy="{y:.1f}" r="4.5" fill="{GRAY}"/>', t(sx(a) - 9, y + 3, n0(a), 9, "end")]
            continue
        out += [rect(sx(a), y - 6, sx(b) - sx(a), 12, BLUE if nm.startswith("DCF") else LIGHT), t(sx(a) - 4, y + 3, n0(a), 9, "end"), t((sx(price) if -2 < sx(price) - sx(b) < 40 else sx(b)) + 4, y + 3, n0(b), 9, "start")]
    out += [line(sx(price), 14, sx(price), h, INK, 1.2, "5 3"), t(sx(price) + 3, 10, f"기준주가 {n0(price)}원", 9, "start", INK, "bold")]
    out += [line(sx(value), 14, sx(value), h, ORANGE, 1.6), t(sx(value) - 3, 10, f"적정가치 {n0(value)}원", 9, "end", INK, "bold")]
    return svg(w, h, out)
