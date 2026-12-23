"""Excel 계산 결과와 파이썬 독립 계산을 대조하고, 모델의 방향성을 확인한다."""
import json
import sys
from pathlib import Path
import openpyxl
import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))
import model

WB = openpyxl.load_workbook(ROOT / "model" / "Vitzrocell_Financial_Model.xlsx", data_only=True)
FX = openpyxl.load_workbook(ROOT / "model" / "Vitzrocell_Financial_Model.xlsx")
M = json.loads((ROOT / "model" / "cell_map.json").read_text())
DATA = model.load()
FX9 = model.drivers(DATA)["fx9"]

CASES = dict(base={}, bear=dict(case="bear"), bull=dict(case="bull"), fx1240=dict(fx=1240), fx1290=dict(fx=1290), fx1390=dict(fx=1390), fx1440=dict(fx=1440),
             fxavg=dict(fx=FX9), g_dn=dict(g_adj=-.02), g_up=dict(g_adj=.02), m_dn=dict(m_adj=-.02), m_up=dict(m_adj=.02), nb0=dict(new_scale=0),
             nb3300=dict(new_scale=5), noexp=dict(expand=False), h20=dict(hedge=.2), h50=dict(hedge=.5))


@pytest.mark.parametrize("key", CASES)
def test_case_value_matches_excel(key):
    assert WB["Cases"][f"C{M['CS'][key]}"].value == pytest.approx(model.run(data=DATA, **CASES[key])["value"], abs=0.5)


def test_forecast_matches_excel():
    o = model.run(data=DATA)
    f = o["forecast"]
    for i, c in enumerate("HIJKL"):
        assert WB["Forecast"][f"{c}{M['F']['rev']}"].value == pytest.approx(f.revenue.iloc[i], abs=.05)
        assert WB["Forecast"][f"{c}36"].value == pytest.approx(f.ebit.iloc[i], abs=.05)
        assert WB["Forecast"][f"{c}40"].value == pytest.approx(f.net_income.iloc[i], abs=.05)
        assert WB["DCF"][f"{c}21"].value == pytest.approx(f.fcff.iloc[i], abs=.05)
    assert WB["Forecast"]["G36"].value == pytest.approx(o["op26"], abs=.05)


def test_wacc_growth_table():
    s = WB["DCF"]
    for r in range(67, 73):
        for c in "CDEFG":
            assert s[f"{c}{r}"].value == pytest.approx(model.run(data=DATA, wacc=s[f"B{r}"].value, tg=s[f"{c}66"].value)["value"], abs=0.5)


def test_implied_growth_reproduces_price():
    g = WB["DCF"]["D63"].value
    assert model.run(data=DATA, tg=g)["value"] == pytest.approx(WB["DCF"]["D44"].value, abs=1)


def test_no_errors_and_all_checks_pass():
    for ws in WB:
        for row in ws.iter_rows():
            for c in row:
                assert not (isinstance(c.value, str) and c.value.startswith("#")), f"{ws.title}!{c.coordinate}"
    a, b = M["CHK"]
    assert all(WB["Checks"][f"F{r}"].value is True for r in range(a, b + 1))


def test_calculation_sheets_have_no_hardcoded_forecast():
    """추정 구간의 값은 모두 수식이어야 한다."""
    for sheet, rows in (("Forecast", list(range(18, 28)) + list(range(32, 43))), ("DCF", list(range(6, 11)) + list(range(14, 22)))):
        for r in rows:
            for c in "HIJKL":
                v = FX[sheet][f"{c}{r}"].value
                assert v is None or str(v).startswith("="), f"{sheet}!{c}{r}"


def test_direction():
    v = lambda **k: model.run(data=DATA, **k)["value"]
    assert v(case="bear") < v() < v(case="bull")
    assert v(fx=1240) < v() < v(fx=1440)
    assert v(wacc=.106) < v() < v(wacc=.086)
    assert v(g_adj=.02) > v()


def _relative(formula, col):
    """열 상대참조를 현재 열과의 거리로 바꿔 수식 모양을 비교한다. 절대참조($)는 그대로 둔다."""
    import re
    from openpyxl.utils import column_index_from_string as idx
    return re.sub(r"(?<![$A-Za-z!'])([A-Z]{1,2})(\$?\d+)", lambda m: f"[{idx(m[1]) - idx(col)}]{m[2]}", formula.replace("!", "! "))


def test_projection_formulas_are_consistent():
    """2028~2031년 수식의 모양이 행마다 같아야 한다 (중간에 덮어쓴 값 방지)."""
    for sheet, rows in (("Forecast", list(range(18, 28)) + list(range(32, 43))), ("DCF", list(range(6, 11)) + list(range(14, 23)))):
        for r in rows:
            shapes = {_relative(str(FX[sheet][f"{c}{r}"].value), c) for c in "IJKL" if FX[sheet][f"{c}{r}"].value is not None}
            # Assumptions 시트는 열 위치가 4칸 어긋나지만 간격이 같아 모양이 하나로 모인다
            assert len(shapes) <= 1, f"{sheet} {r}행: {shapes}"


def test_no_hidden_sheets_or_external_links():
    assert all(ws.sheet_state == "visible" for ws in FX)
    assert 8 <= len(FX.sheetnames) <= 12
    for ws in FX:
        for row in ws.iter_rows():
            for c in row:
                assert not (isinstance(c.value, str) and c.value.startswith("=") and "[" in c.value), f"{ws.title}!{c.coordinate}"
