"""Excel 모델과 같은 로직을 파이썬으로 독립 계산한다. 단위: 억원, 원/주.

tests/test_model.py가 이 결과와 Excel 계산 결과를 대조한다.
"""
from __future__ import annotations
import json
from pathlib import Path
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
RAW = ROOT / "data" / "raw"
GROUPS = ["bobbin", "high_temp", "wound", "defense_other", "service"]
G_KEY = dict(bobbin="g_bobbin", high_temp="g_hightemp", wound="g_wound", defense_other="g_defense", service="g_service")
Q4_KEY = dict(bobbin="q4_bobbin", high_temp="q4_hightemp", wound="q4_wound", defense_other="q4_defense", service="q4_service")
EOK = 1e8


def load():
    a = json.loads((ROOT / "data" / "assumptions.json").read_text(encoding="utf-8"))
    is_ = pd.read_csv(RAW / "dart_3q26.csv").set_index("key")
    bs = pd.read_csv(RAW / "balance_3q26.csv").set_index("key")
    ps = pd.read_csv(RAW / "product_sales.csv")
    qt = pd.read_csv(RAW / "quarterly.csv").set_index("quarter")
    return a, is_, bs, ps, qt


def drivers(data=None):
    """공시 수치에서 가정의 출발점(4Q25 매출, 수출 비중, 기준 이익률)을 계산한다."""
    a, is_, bs, ps, qt = data or load()
    parent = ps[ps.group.isin(GROUPS)]
    s = parent.groupby("group")[["fy2025", "m9_2026", "m9_2026_export"]].sum() / 100
    m9_25 = parent.groupby("group").m9_2025.sum() / 100
    m9_25["defense_other"] = ps.loc[ps.group == "subtotal_9m25", "m9_2025"].iloc[0] / 100
    q4_25 = s.fy2025 - m9_25
    export = s.m9_2026_export / s.m9_2026
    inn = is_.loc["innova_revenue", "m9_2026"] / EOK
    rev9 = is_.loc["revenue", "m9_2026"] / EOK
    elim = (rev9 - s.m9_2026.sum() - inn) / inn
    c = {k: v["value"] for k, v in a["common"].items()}
    inn_margin25 = bs.loc["innova_ni_2025", "dec_2025"] / bs.loc["innova_op_2025", "dec_2025"]
    inn_ebit9 = bs.loc["innova_ni_9m26", "sep_2026"] / EOK / inn_margin25
    ppa9 = (is_.loc["amortization", "m9_2026"] - is_.loc["amortization", "m9_2025"]) / EOK
    op9 = is_.loc["operating_income", "m9_2026"] / EOK
    core_op9 = op9 - inn_ebit9 + ppa9 + c["severance"]
    m0 = core_op9 / (rev9 - inn)
    fx = qt.fx_avg
    fx9 = fx[["1Q26", "2Q26", "3Q26"]].mean()
    return dict(q4_25=q4_25, m9=s.m9_2026, m9_25=m9_25, export=export, export_all=s.m9_2026_export.sum() / s.m9_2026.sum(),
                inn9=inn, rev9=rev9, elim=elim, m0=m0, fx9=fx9, fx4q25=fx["4Q25"], op9=op9, inn_ebit9=inn_ebit9, ppa9=ppa9,
                da9=(is_.loc["depreciation", "m9_2026"] + is_.loc["amortization", "m9_2026"]) / EOK,
                ni9=is_.loc["net_income", "m9_2026"] / EOK)


def core_margin(d, fx, hedge):
    """기준 이익률을 환율 변화에 맞춰 환산한다. 매출은 수출 비중만큼, 원가는 연동 비율만큼 움직인다."""
    k = fx / d["fx9"] - 1
    return 1 - (1 - d["m0"]) * (1 + hedge * k) / (1 + d["export_all"] * k)


def run(case="base", fx=None, g_adj=0.0, m_adj=0.0, new_scale=1.0, expand=True, wacc=None, tg=None, hedge=None, data=None):
    data = data or load()
    a, is_, bs, ps, qt = data
    d = drivers(data)
    c = {k: v["value"] for k, v in a["common"].items()}
    y = {k: v[case] for k, v in a["yearly"].items()}
    fx = fx or a["case_scalar"]["fx"][case]
    p_fire = a["case_scalar"]["p_fire"][case]
    h = c["hedge"] if hedge is None else hedge
    t = c["tax"]
    beta = c["beta_raw"] * 2 / 3 + 1 / 3
    w = round(c["rf"] + beta * c["mrp"], 3) if wacc is None else wacc
    tg = c["tg"] if tg is None else tg

    f4 = c["fx_4q26"] / d["fx4q25"] - 1
    q4 = {g: d["q4_25"][g] * (1 + c[Q4_KEY[g]]) * (1 + d["export"][g] * f4) for g in GROUPS}
    inn4 = c["q4_innova"]
    core4 = sum(q4.values()) + d["elim"] * inn4
    r4 = core4 + inn4
    op4 = core4 * core_margin(d, c["fx_4q26"], h) + inn4 * y["m_innova"][0] - d["ppa9"] / 3
    rev26 = d["rev9"] + r4
    op26 = d["op9"] + op4
    fin = (bs.loc[["cash", "st_fin", "lt_fin"], "sep_2026"].sum()) / EOK
    ni26 = d["ni9"] + (op4 + fin * c["fin_yield"] / 4) * (1 - t)

    fx26 = (d["fx9"] * 3 + c["fx_4q26"]) / 4
    r = fx / fx26 - 1
    cur = {g: (q4[g] + d["m9"][g]) * (1 + d["export"][g] * r) for g in GROUPS}
    inn = (d["inn9"] + inn4) * (1 + r)
    m = core_margin(d, fx, h)
    da_m = d["da9"] / 9 * 12
    mc_prev = c["maint"] * rev26
    prev = rev26
    e4 = c["exp_4q26"] if expand else 0
    spent = [e4]
    minor = c["fire_minor_p"] * is_.loc["fire_loss", "q3_2026"] / EOK
    rows = []
    for i in range(5):
        for g in GROUPS:
            cur[g] *= 1 + y[G_KEY[g]][i] + g_adj
        inn *= 1 + y["g_innova"][i] + g_adj
        core = sum(cur.values()) + d["elim"] * inn
        exp = y["exp_capex"][i] if expand else 0
        nb = y["new_rev"][i] * new_scale if expand else 0
        start = y["new_start"][i] if expand else 0
        rev = core + inn + nb
        da_e = sum(spent) / c["life"] + exp / c["life"] / 2
        spent.append(exp)
        core_e = core * (m + y["m_drift"][i] + m_adj)
        inn_e = inn * y["m_innova"][i] - y["ppa"][i]
        nb_e = nb * y["new_margin"][i] + start - da_e
        ebit = core_e + inn_e + nb_e
        maint = (core + inn) * c["maint"]
        da_m += (mc_prev - da_m) / c["da_speed"]
        mc_prev = maint
        dn = c["nwc"] * (rev - prev)
        prev = rev
        fire = (p_fire * c["fire_major_loss"] * core_e + minor) * (1 - t)
        da = da_m + da_e + y["ppa"][i]
        fcff = ebit * (1 - t) + da - maint - exp - dn - fire
        rows.append(dict(core=core, innova=inn, new=nb, revenue=rev, core_ebit=core_e, innova_ebit=inn_e, new_ebit=nb_e,
                         ebit=ebit, da=da, maint=maint, exp=exp, dnwc=dn, fire=fire, fcff=fcff,
                         net_income=(ebit + fin * c["fin_yield"]) * (1 - t), **{k: cur[k] for k in GROUPS}))
    f = pd.DataFrame(rows, index=a["years"])
    n = [i + 0.5 for i in range(5)]
    pv = sum(x / (1 + w) ** k for x, k in zip(f.fcff, n))
    last = f.iloc[-1]
    tv = (last.ebit * (1 - t) - last.fire) * (1 + tg) * (1 - tg / c["ronic"]) / (w - tg)
    pv_tv = tv / (1 + w) ** n[-1]
    stub = op4 * (1 - t) + d["da9"] / 3 - c["maint"] * r4 - e4
    lease = bs.loc[["lease_st", "lease_lt"], "sep_2026"].sum() / EOK
    pension = bs.loc["pension", "sep_2026"] / EOK * (1 - t)
    itron = bs.loc["itron_usd", "sep_2026"] * c["fx_spot"] / EOK * c["lit_p"] * (1 - t)
    equity = pv + pv_tv + stub + fin - lease - pension - itron
    shares = (bs.loc["shares_issued", "sep_2026"] - bs.loc["treasury", "sep_2026"])
    return dict(forecast=f, value=equity * EOK / shares, ev=pv + pv_tv + stub, pv=pv, pv_tv=pv_tv, stub=stub, equity=equity, fin=fin,
                lease=lease, pension=pension, itron=itron, shares=shares, wacc=w, core_margin=m, rev4=r4, op4=op4, rev26=rev26,
                op26=op26, ni26=ni26, q4=q4, drivers=d)


if __name__ == "__main__":
    for k in ("bear", "base", "bull"):
        o = run(k)
        print(k, round(o["value"]), round(o["core_margin"], 4), o["wacc"])
    o = run()
    print(o["forecast"].round(1).T)
    print({k: round(v, 1) for k, v in o.items() if isinstance(v, float)})
    print({k: round(v, 4) if isinstance(v, float) else v for k, v in o["drivers"].items() if not hasattr(v, "index")})
    for f in (1240, 1290, 1340, 1390, 1440, 1462.8):
        print(f, round(run(fx=f)["value"]))
