"""보고서용 SVG 차트. 글자는 회색 계열, 색은 막대에만 쓴다."""
from html import escape

BLUE, ORANGE, GRAY, LIGHT = "#257de0", "#f47230", "#8a94a3", "#c9d0d9"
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


def columns(labels, series, colors, names=None, w=360, h=170, fmt=n0, ref=None, ref_label="", highlight=None, note=None):
    """묶은 세로 막대. ref는 점선 기준선."""
    top, bot = 24 if (names and len(series) > 1) else 14, h - 18
    mx = max([max(s) for s in series] + ([ref] if ref else [])) * 1.1
    out, slot = [], w / len(labels)
    k = len(series)
    bw = min(34 if ref else 26, slot * .74 / k)
    y = lambda v: bot - (bot - top) * v / mx
    for i, lab in enumerate(labels):
        x0 = slot * i + slot / 2 - (bw * k + 2 * (k - 1)) / 2
        for j, s in enumerate(series):
            c = colors[j]
            if highlight is not None and k == 1:
                c = BLUE if i in highlight else LIGHT
            x = x0 + j * (bw + 2)
            out += [rect(x, y(s[i]), bw, bot - y(s[i]), c), t(x + bw / 2, y(s[i]) + (12 if ref else -3.5), fmt(s[i]), 8.5, color="#ffffff" if ref and c == BLUE else INK)]
        out.append(t(slot * i + slot / 2, h - 5, lab, 8.5, color=MUTED))
    out.append(line(0, bot, w, bot, GRAY))
    if ref:
        out += [line(0, y(ref), w, y(ref), MUTED, 1.2, "5 3"), t(0, y(ref) - 4, ref_label, 8.5, "start", INK, "bold")]
    if names and k > 1:
        x = 0
        for nme, c in zip(names, colors):
            out += [rect(x, 2, 8, 8, c), t(x + 11, 10, nme, 8.5, "start", MUTED)]
            x += 11 + len(nme) * 9 + 14
    return svg(w, h, out)


def stacked(labels, series, colors, names, w=360, h=170):
    top, bot = 26, h - 18
    tot = [sum(s[i] for s in series) for i in range(len(labels))]
    mx, slot, out = max(tot) * 1.1, w / len(labels), []
    for i, lab in enumerate(labels):
        x, y = slot * i + slot / 2 - 13, bot
        for s, c in zip(series, colors):
            hh = (bot - top) * s[i] / mx
            if s[i] <= 0:
                continue
            out.append(rect(x, y - hh, 26, hh - 1.5, c))
            if hh > 13:
                out.append(t(x + 13, y - hh / 2 + 2.5, n0(s[i]), 8, color="#ffffff" if c == BLUE else INK))
            y -= hh
        out += [t(x + 13, y - 4, n0(tot[i]), 8.5, weight="bold"), t(slot * i + slot / 2, h - 5, lab, 8.5, color=MUTED)]
    out.append(line(0, bot, w, bot, GRAY))
    x = 0
    for nme, c in zip(names, colors):
        out += [rect(x, 2, 8, 8, c), t(x + 11, 10, nme, 8.5, "start", MUTED)]
        x += 11 + len(nme) * 9 + 14
    return svg(w, h, out)


def waterfall(items, w=720, h=185, lo=16000):
    """items: (이름, 값, 'total'|'delta'). 세로축은 lo부터 시작하며 차트에 표시한다."""
    top, bot = 22, h - 32
    run, pts = 0, []
    for nm, v, k in items:
        a, b = (lo, v) if k == "total" else (run, run + v)
        run = v if k == "total" else run + v
        pts.append((nm, v, k, a, b))
    mx = max(max(p[3], p[4]) for p in pts) * 1.01
    y = lambda v: bot - (bot - top) * (v - lo) / (mx - lo)
    slot, out = w / len(items), []
    for i, (nm, v, k, a, b) in enumerate(pts):
        x = slot * i + slot / 2 - 22
        c = GRAY if k == "total" else (BLUE if v >= 0 else ORANGE)
        out.append(rect(x, y(max(a, b)), 44, abs(y(a) - y(b)), c))
        out.append(t(x + 22, y(max(a, b)) - 4, n0(v) if k == "total" else ("+" if v >= 0 else "") + n0(v), 9.5, weight="bold"))
        if i < len(pts) - 1:
            out.append(line(x + 44, y(b), x + slot, y(b), GRAY, .8))
        for q, s in enumerate(nm.split("|")):
            out.append(t(x + 22, h - 18 + q * 11, s, 9, color=MUTED))
    out.append(line(0, bot, w, bot, GRAY))
    return svg(w, h, out)


def hbars(items, w=360, h=150, left=128):
    """양수와 음수를 0 기준으로 그리는 가로 막대."""
    mn, mx = min(0, min(v for _, v in items)), max(0, max(v for _, v in items))
    pad = 36
    sc = (w - left - 2 * pad) / (mx - mn)
    x0 = left + pad - mn * sc
    row, out = h / len(items), []
    for i, (nm, v) in enumerate(items):
        y = row * i + row / 2
        x = x0 if v >= 0 else x0 + v * sc
        out += [t(0, y + 3, nm, 9, "start", INK), rect(x, y - 6, abs(v) * sc, 12, BLUE if v >= 0 else ORANGE)]
        s = f"{v:+,.1f}"
        out.append(t(x0 + v * sc + (4 if v >= 0 else -4), y + 3, s, 9, "start" if v >= 0 else "end", weight="bold"))
    out.append(line(x0, 0, x0, h, GRAY))
    return svg(w, h, out)


def football(items, price, value, w=720, h=170, left=190):
    """items: (이름, 하단, 상단, 중간)."""
    lo, hi = 10000, 38000
    sx = lambda v: left + (w - left - 40) * (v - lo) / (hi - lo)
    top, row, out = 22, (h - 24) / len(items), []
    for i, (nm, a, b, m) in enumerate(items):
        y = top + row * i + row / 2
        out.append(t(0, y + 3, nm, 9.5, "start"))
        if b - a < 1:
            out.append(f'<circle cx="{sx(a):.1f}" cy="{y:.1f}" r="5" fill="{GRAY}"/>')
            out.append(t(sx(a) - 9, y + 3, n0(a), 9, "end"))
            continue
        c = BLUE if nm.startswith("DCF") else LIGHT
        out += [rect(sx(a), y - 6.5, sx(b) - sx(a), 13, c), t(sx(a) - 4, y + 3, n0(a), 9, "end"), t(sx(b) + 4, y + 3, n0(b), 9, "start")]
    out += [line(sx(price), 14, sx(price), h, INK, 1.2, "5 3"), t(sx(price) + 3, 10, f"기준주가 {n0(price)}원", 9, "start", INK, "bold")]
    out += [line(sx(value), 14, sx(value), h, ORANGE, 1.6), t(sx(value) - 3, 10, f"적정가치 {n0(value)}원", 9, "end", INK, "bold")]
    return svg(w, h, out)


def risk_matrix(items, w=300, h=210):
    """items: (번호, 발생 가능성 1~3, 가치 영향 1~3)."""
    x0, y0, cw, ch, out = 34, 6, (w - 38) / 3, (h - 38) / 3, []
    shade = {2: "#f3f6f9", 3: "#e6ecf3", 4: "#d3deea", 5: "#b9cbe0", 6: "#9db7d5"}
    for i in range(3):
        for j in range(3):
            out.append(rect(x0 + i * cw + 1, y0 + (2 - j) * ch + 1, cw - 2, ch - 2, shade[i + j + 2]))
    cell = {}
    for no, p, v in items:
        k = cell[(p, v)] = cell.get((p, v), 0) + 1
        cx, cy = x0 + (p - 1) * cw + 18 + (k - 1) * 24, y0 + (3 - v) * ch + ch / 2
        out += [f'<circle cx="{cx:.1f}" cy="{cy:.1f}" r="9.5" fill="{INK}"/>', t(cx, cy + 3.4, no, 10, color="#fff", weight="bold")]
    for i, s in enumerate(("낮음", "중간", "높음")):
        out += [t(x0 + cw * (i + .5), h - 19, s, 9, color=MUTED), t(28, y0 + ch * (2.5 - i) + 3, s, 9, "end", MUTED)]
    out += [t(x0 + cw * 1.5, h - 5, "발생 가능성 →", 9, color=INK)]
    return svg(w, h, out)
