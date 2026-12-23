"""원자료가 서로 맞는지, 가정에 근거가 있는지 확인한다."""
import json
from pathlib import Path
import pandas as pd
import pytest

ROOT = Path(__file__).resolve().parents[1]
R = {f.stem: pd.read_csv(f) for f in (ROOT / "data" / "raw").glob("*.csv")}
A = json.loads((ROOT / "data" / "assumptions.json").read_text(encoding="utf-8"))
I = R["dart_3q26"].set_index("key")
SRC = set(R["sources"].source_id)


@pytest.mark.parametrize("c", ["q3_2026", "m9_2026", "q3_2025", "m9_2025"])
def test_income_statement_adds_up(c):
    x = I[c]
    assert x.revenue - x.cogs == pytest.approx(x.gross_profit, abs=2)
    assert x.gross_profit - x.sga == pytest.approx(x.operating_income, abs=2)
    assert x.operating_income + x.nonop == pytest.approx(x.pretax, abs=2)
    assert x.pretax - x.tax == pytest.approx(x.net_income, abs=2)


@pytest.mark.parametrize("c", ["fy2024", "fy2025", "m9_2025", "m9_2026", "q3_2025", "q3_2026"])
def test_cost_by_nature_adds_up(c):
    n = R["cost_nature"].set_index("key")[c].fillna(0)
    assert n.drop("total").sum() == n.total


@pytest.mark.parametrize("a,b", [("m9_2026", "m9_2026"), ("m9_2025", "m9_2025"), ("q3_2026", "q3_2026"), ("q3_2025", "q3_2025")])
def test_cost_by_nature_equals_income_statement(a, b):
    assert R["cost_nature"].set_index("key").loc["total", a] * 1000 == pytest.approx(I.loc["cogs", b] + I.loc["sga", b], rel=1e-6)


def test_ppe_rollforward():
    p = R["ppe"].set_index("key").drop(columns=["item", "life"])
    assert (p.open + p.acquired + p.disposed + p.depreciation + p.transfer + p.other - p.close).abs().max() <= 2


def test_ppa_rollforward_and_life():
    f = R["facts"].set_index("key").value.astype(float)
    assert f.cust_amort / f.cust_open == pytest.approx(.75 / 4.75, rel=.06)


def test_sources_exist():
    for t in ("facts", "fx", "external"):
        for s in R[t].source:
            assert s in SRC, (t, s)


def test_every_assumption_has_reason():
    for k, v in {**A["common"], **A["yearly"], **A["case_scalar"]}.items():
        assert v["why"] and v["kind"], k
