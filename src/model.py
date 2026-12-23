"""Excel 모델과 같은 구조를 파이썬으로 독립 계산한다. 단위: 억원, 원/주.

tests/test_model.py가 이 결과와 Excel 계산 결과를 대조한다. 보고서 숫자는 Excel에서만 읽는다.
"""
from __future__ import annotations
import datetime as dt
import json
from pathlib import Path
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
RAW = ROOT / "data" / "raw"
G = ["bobbin", "high_temp", "wound", "ampoule", "thermal", "other", "service"]
DEP = ["building", "structure", "machinery", "vehicle", "tool", "fixture", "facility", "mold"]


def load():
    d = {f.stem: pd.read_csv(f) for f in RAW.glob("*.csv")}
    d["a"] = json.loads((ROOT / "data" / "assumptions.json").read_text(encoding="utf-8"))
    return d


def base(d):
    """공시 수치에서 추정의 출발점을 계산한다."""
    c = {k: v["value"] for k, v in d["a"]["common"].items()}
    fx = d["fx"].set_index("key").value.astype(float)
    F = d["facts"].set_index("key").value.astype(float)
    I = d["dart_3q26"].set_index("key")
    B = d["balance_3q26"].set_index("key")
    N = d["cost_nature"].set_index("key") / 1 if False else d["cost_nature"].set_index("key").drop(columns="item").fillna(0) / 1e5
    P = d["ppe"].set_index("key").drop(columns="item") / 1
    A = d["annual"].set_index("item").drop(columns=["unit", "source"]) / 100
    ps = d["product_sales"]
    s = ps[ps.group.isin(G)].groupby("group")[["fy2024", "fy2025", "m9_2025", "m9_2026", "m9_2026_export"]].sum() / 100
    dt25 = ps.loc[ps.group == "subtotal_9m25", "m9_2025"].iloc[0] / 100
    de = ["ampoule", "thermal", "other"]
    q4 = s.fy2025 - s.m9_2025
    for g in de:
        q4[g] = (s.fy2025[de].sum() - dt25) * s.fy2025[g] / s.fy2025[de].sum()
    is9 = lambda k: I.loc[k, "m9_2026"] / 1e8
    o = dict(c=c, fx=fx, F=F, s=s, q4_25=q4)
    o["fx9"] = fx[["usd_1q26", "usd_2q26", "usd_3q26"]].mean()
    o["u"] = s.m9_2026_export / s.m9_2026 * c["usd_share"]
    cad25 = F.cash_cad_krw * 1000 / F.cash_cad
    o["cad9"] = (F.cust_amort * 1000) / (F.cust_open * 1000 / cad25 / 4.75 * .75)
    o["cad_x"] = fx.cad_spot / fx.usd_spot
    o["inn9"] = is9("innova_revenue")
    o["inn9c"] = o["inn9"] * 1e8 / o["cad9"] / 1e6
    o["rev9"], o["op9"], o["ni9"] = is9("revenue"), is9("operating_income"), is9("net_income")
    o["elim"] = (o["rev9"] - s.m9_2026.sum() - o["inn9"]) / o["inn9"]
    o["m_inn9"] = B.loc["innova_ni_9m26", "sep_2026"] / 1e8 / (B.loc["innova_ni_2025", "dec_2025"] / B.loc["innova_op_2025", "dec_2025"]) / o["inn9"]
    inn_cost = o["inn9"] * (1 - o["m_inn9"])
    n = N.m9_2026
    o["ppa9"] = (F.cust_amort + F.tech_amort) / 1e5
    o["ppa_left"] = (F.cust_close + F.tech_close) / 1e5
    o["oth_am9"] = n.amort - o["ppa9"]
    o["gr"] = n.goods / (F.goods_sales_9m26 / 1e5)
    th = s.m9_2026.thermal * o["gr"]
    mat, lab = n.raw + n.invchg + n.goods - th, n.labor - c["severance"]
    var, ex, fix = n.outsource + n.power, n.exportcost, n.fees + n.other
    pool = mat + lab + var + ex + fix
    k = 1 - inn_cost / pool
    o["cost"] = dict(mat=mat * k, lab=lab * k, var=var * k, ex=ex * k, fix=fix * k)
    o["pool"], o["raw"] = pool, dict(mat=mat, lab=lab, var=var, ex=ex, fix=fix)
    o["dep9"] = n.dep
    sg = I.loc["sga", "m9_2026"] / 1e8
    pay = (F.sga_pay + F.sga_retire + F.sga_welfare) / 1e5 - c["severance"]
    o["sg_dep"] = F.sga_dep / 1e5 / n.dep
    o["sg_lab"] = pay / lab
    o["sg_oth"] = (sg - c["severance"] - n.amort - F.sga_dep / 1e5 - pay) / (ex + fix)
    o["sga9"] = sg
    o["umat"] = F.ap_usd_krw / F.ap_total if c["umat"] == "calc" else c["umat"]
    b9, b25 = (lambda k: B.loc[k, "sep_2026"] / 1e8), (lambda k: B.loc[k, "dec_2025"] / 1e8)
    o["b9"] = b9
    r25, cg25 = A.loc["revenue", "fy2025"], A.loc["revenue", "fy2025"] - A.loc["gross_profit", "fy2025"]
    ttm_r = r25 + o["rev9"] - I.loc["revenue", "m9_2025"] / 1e8
    ttm_c = cg25 + is9("cogs") - I.loc["cogs", "m9_2025"] / 1e8
    avg = lambda k, x, y: (b25(k) / x + b9(k) / y) / 2 * 365
    o["dso"], o["dio"], o["dpo"] = avg("receivables", r25, ttm_r), avg("inventory", cg25, ttm_c), avg("payables", cg25, ttm_c)
    yr = ["fy2021", "fy2022", "fy2023", "fy2024", "fy2025"]
    o["maint"] = A.loc["capex", yr].sum() / A.loc["revenue", yr].sum()
    o["ppe"] = P
    o["cogs9"] = is9("cogs")
    return o


def run(case="base", fx=None, g_adj=0.0, m_adj=0.0, new_mult=1.0, expand=1, umat=None, dio_adj=0.0, done=None, exp4=None, wacc=None, tg=None, ronic=None, d=None):
    d = d or load()
    o = base(d)
    c, a = o["c"], d["a"]
    y = {k: v[case] for k, v in a["yearly"].items()}
    fxy = [fx] * 5 if fx else y["fx"]
    spent = c["exp_done"] if done is None else done
    exp4 = c["exp_4q26"] if exp4 is None else exp4
    v0, b0, ye = (dt.date.fromisoformat(c["val_date"]), dt.date.fromisoformat(c["bs_date"]), dt.date(2026, 12, 31))
    stub, passed = (ye - v0).days, (v0 - b0).days
    share = stub / (ye - b0).days
    um = o["umat"] if umat is None else umat
    t = c["tax"]
    X = ["4Q26", "2027", "2028", "2029", "2030", "2031"]
    usd = [o["fx"].usd_4q26] + fxy
    cad = [o["fx"].cad_4q26] + [v * o["cad_x"] for v in fxy]
    lag = c["fx_lag"] / 4
    usd_c = [o["fx"].usd_3q26 * c["fx_lag"] + o["fx"].usd_4q26 * (1 - c["fx_lag"])] + [usd[max(i - 1, 0)] * lag + usd[i] * (1 - lag) for i in range(1, 6)]
    k4 = o["fx9"] / o["fx"].usd_4q25 - 1
    V = {g: [o["q4_25"][g] * (1 + o["u"][g] * k4) * (1 + c["q4_" + g])] for g in G}
    for g in G:
        prev = V[g][0] + o["s"].m9_2026[g]
        for i in range(5):
            prev *= 1 + y["g_" + g][i] + g_adj
            V[g].append(prev)
    R = {g: [V[g][i] * (1 + o["u"][g] * (usd[i] / o["fx9"] - 1)) for i in range(6)] for g in G}
    ic = [o["inn9c"] / 3 * (1 + c["q4_innova"])]
    prev = o["inn9c"] + ic[0]
    for i in range(5):
        prev *= 1 + y["g_innova"][i] + g_adj
        ic.append(prev)
    inn = [q * r / 100 for q, r in zip(ic, cad)]
    nb = [0] + [v * new_mult * expand for v in y["new_rev"]]
    arev = [sum(R[g][i] for g in G) + o["elim"] * inn[i] for i in range(6)]
    rev = [arev[i] + inn[i] + nb[i] for i in range(6)]
    # 물량 지수: 열전지(상품)를 뺀 고정환율 매출
    q9 = sum(o["s"].m9_2026[g] for g in G if g != "thermal")
    q = [sum(V[g][i] for g in G if g != "thermal") for i in range(6)]
    q26 = q9 + q[0]
    grow = [q[1] / q26 - 1] + [q[i] / q[i - 1] - 1 for i in range(2, 6)]
    C = o["cost"]
    mat = [C["mat"] * q[i] / q9 * (1 + um * (usd_c[i] / o["fx9"] - 1)) for i in range(6)]
    var = [C["var"] * q[i] / q9 for i in range(6)]
    kr9 = sum(o["s"].m9_2026[g] for g in G if g != "thermal")
    exc = [C["ex"] * sum(R[g][i] for g in G if g != "thermal") / kr9 for i in range(6)]
    lab, fix = [C["lab"] / 3 + c["season_labor"]], [C["fix"] / 3]
    pl, pf = C["lab"] + lab[0], C["fix"] + fix[0]
    for i in range(5):
        pl *= (1 + c["wage"]) * (1 + c["labor_el"] * grow[i])
        pf *= (1 + c["cpi"]) * (1 + c["fix_el"] * grow[i])
        lab.append(pl)
        fix.append(pf)
    thc = [R["thermal"][i] * o["gr"] for i in range(6)]
    drift = [0] + y["m_drift"]
    adj = m_adj
    a_ebitda = [arev[i] * (1 + drift[i] + (adj if i else 0)) - mat[i] - var[i] - exc[i] - lab[i] - fix[i] - thc[i] for i in range(6)]
    mi = [y["m_innova"][0]] + y["m_innova"]
    i_ebitda = [inn[i] * mi[i] for i in range(6)]
    n_ebitda = [0] + [nb[i + 1] * y["new_margin"][i] + y["new_start"][i] * expand for i in range(5)]
    # CAPEX와 상각비
    P = o["ppe"]
    exist = []
    for i in range(6):
        e = 0
        for k in DEP:
            ann = -P.depreciation[k] / 1e5 / .75
            nbv = P.close[k] / 1e5
            done = 0 if i == 0 else ann * (.25 + i - 1)
            e += max(0, min(ann * (.25 if i == 0 else 1), nbv - done))
        exist.append(e)
    rou = -P.depreciation["rou"] / 1e5 / .75
    maint = [o["maint"] * (rev[i] - nb[i]) for i in range(6)]
    # 증설: 계획 총액 - 기집행 - 4Q26 = 잔여액. 4Q26 중 평가기준일 이전 일수분은 미실행이어도 이미 쓴 돈
    left = max(0, c["exp_plan"] - spent - exp4)
    ex = [exp4 * (1 - share + share * expand)] + [v / sum(y["exp_capex"]) * left * expand for v in y["exp_capex"]]
    ex_dep = [exp4] + ex[1:]
    cip = P.close["cip"] / 1e5
    dm, de = [], []
    for i in range(6):
        frac = .25 if i == 0 else 1
        dm.append(((cip if i == 0 else cip + sum(maint[:i])) + (maint[i] / 2 if i else maint[0] / 2)) / c["life_m"] * frac)
        de.append((sum(ex_dep[:i]) + ex_dep[i] / 2) / c["life_e"] * frac * (1 if i == 0 else expand))
    rou_ = [rou / 4] + [rou] * 5
    ppa = [o["ppa_left"] / 16] + [o["ppa_left"] / 4] * 3 + [o["ppa_left"] * 3 / 16, 0]
    oam = [o["oth_am9"] / 3] + [o["oth_am9"] / .75] * 5
    da = [exist[i] + dm[i] + de[i] + rou_[i] + ppa[i] + oam[i] for i in range(6)]
    dep = [da[i] - ppa[i] - oam[i] for i in range(6)]
    ebit = [a_ebitda[i] + i_ebitda[i] + n_ebitda[i] - da[i] for i in range(6)]
    # 판관비
    sga = []
    for i in range(6):
        ick = inn[i] * (1 - mi[i]) / o["pool"]
        sga.append(o["sg_lab"] * (lab[i] + ick * o["raw"]["lab"]) + o["sg_oth"] * (exc[i] + fix[i] + ick * (o["raw"]["ex"] + o["raw"]["fix"])) + ppa[i] + oam[i] + dep[i] * o["sg_dep"])
    cogs = [rev[i] - ebit[i] - sga[i] for i in range(6)]
    # 운전자본
    b9 = o["b9"]
    ar, inv, adv, ap = [b9("receivables")], [b9("inventory")], [b9("advances")], [b9("payables")]
    for i in range(6):
        r_, c_ = (rev[0] + o["rev9"], cogs[0] + o["cogs9"]) if i == 0 else (rev[i], cogs[i])
        ar.append(o["dso"] * r_ / 365)
        inv.append((o["dio"] + dio_adj) * c_ / 365)
        adv.append(c["dadv"] * c_ / 365)
        ap.append(o["dpo"] * c_ / 365)
    nwc = [ar[i] + inv[i] + adv[i] - ap[i] for i in range(7)]
    dn = [nwc[i + 1] - nwc[i] for i in range(6)]
    capex = [maint[i] + ex[i] + rou_[i] + oam[i] for i in range(6)]
    fcff = [ebit[i] * (1 - t) + da[i] - capex[i] - dn[i] for i in range(6)]
    # 할인
    beta = c["beta_raw"] * 2 / 3 + 1 / 3
    w = c["rf"] + beta * c["mrp"] if wacc is None else wacc
    tg = c["tg"] if tg is None else tg
    ron = c["ronic"] if ronic is None else ronic
    n = [stub / 365 / 2] + [stub / 365 + i + .5 for i in range(5)]
    before = (fcff[0] + ex[0]) * (1 - share) - exp4 * (1 - share)
    f = [fcff[0] - before] + fcff[1:]
    pv = [x / (1 + w) ** k for x, k in zip(f, n)]
    tv = ebit[-1] * (1 - t) * (1 + tg) * (1 - tg / ron) / (w - tg)
    pv_tv = tv / (1 + w) ** n[-1]
    ev = sum(pv) + pv_tv
    fin9 = b9("cash") + b9("st_fin") + b9("lt_fin") - o["F"].restricted
    roll = before + fin9 * c["fin_yield"] * passed / 365 * (1 - t)
    reval = (o["F"].usd_cash + o["F"].usd_fin) * (o["fx"].usd_spot - o["fx"].usd_sep) / 1e8
    fin = fin9 + roll + reval
    lease = b9("lease_st") + b9("lease_lt")
    pen = b9("pension") * (1 - t)
    itron = b9("itron_usd") * 1e8 * o["fx"].usd_spot / 1e8 * (1 - t)
    eq = ev + fin - lease - pen - itron * c["itron_p"] - c["opcash"] * rev[1]
    sh = (b9("shares_issued") - b9("treasury")) * 1e8
    ni4 = (ebit[0] + fin9 * c["fin_yield"] / 4) * (1 - t)
    nfa, ni, bal = fin9 + fcff[0] + fin9 * c["fin_yield"] / 4 * (1 - t), [o["ni9"] + ni4], []
    bal.append(nfa)
    for i in range(1, 6):
        fi = bal[-1] * c["fin_yield"]
        ni.append((ebit[i] + fi) * (1 - t))
        bal.append(bal[-1] + fcff[i] + fi * (1 - t) - c["payout"] * ni[-2])
    tab = pd.DataFrame(dict(a_rev=arev, innova=inn, new=nb, rev=rev, a_ebitda=a_ebitda, i_ebitda=i_ebitda, n_ebitda=n_ebitda, da=da, ebit=ebit, sga=sga, cogs=cogs,
                            maint=maint, exp=ex, capex=capex, dnwc=dn, fcff=fcff, n=n, pv=pv, mat=mat, lab=lab, var=var, ex=exc, fix=fix, thc=thc,
                            exist=exist, ppa=ppa, usd_c=usd_c, cad=cad, ni=ni, **{k: R[k] for k in G}), index=X)
    rev26, op26 = o["rev9"] + rev[0], o["op9"] + ebit[0]
    return dict(tab=tab, value=eq * 1e8 / sh, ev=ev, eq=eq, pv=sum(pv), pv_tv=pv_tv, fin9=fin9, roll=roll, reval=reval, fin=fin, lease=lease, pension=pen, itron=itron,
                wacc=w, shares=sh, rev26=rev26, op26=op26, ni26=ni[0], base=o, nwc=nwc, ar=ar, inv=inv, adv=adv, ap=ap, bal=bal, share=share, before=before)


if __name__ == "__main__":
    pd.set_option("display.width", 220)
    D = load()
    r = run(d=D)
    o = r["base"]
    print({k: round(float(v), 4) for k, v in o.items() if isinstance(v, (int, float))}, o["cost"], o["raw"], sep="\n")
    print(r["tab"].T.round(1))
    print({k: round(v, 4) for k, v in r.items() if isinstance(v, float)}, [round(x) for x in r["nwc"]], [round(x) for x in r["bal"]])
    for k, kw in dict(base={}, bear=dict(case="bear"), bull=dict(case="bull"), fx1240=dict(fx=1240), fx1440=dict(fx=1440), fx9=dict(fx=o["fx9"]), um50=dict(umat=.5), um90=dict(umat=.9),
                      gm=dict(g_adj=-.02), gp=dict(g_adj=.02), mm=dict(m_adj=-.02), mp=dict(m_adj=.02), nb0=dict(new_mult=0), nb3300=dict(new_mult=5), noexp=dict(expand=0), dio=dict(dio_adj=20)).items():
        z = run(d=D, **kw)
        print(k, round(z["value"]), z["tab"].rev.round(0).tolist(), z["tab"].ebit.round(0).tolist())
