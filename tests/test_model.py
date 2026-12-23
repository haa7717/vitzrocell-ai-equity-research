"""Excel 모델을 파이썬 독립 계산, 공시 수치, 가정 변경 시험으로 검증한다."""
import copy
import json
import re
import shutil
import sys
from pathlib import Path
import openpyxl
import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))
import model as M
import recalc

XL = ROOT / "model" / "Vitzrocell_Financial_Model.xlsx"
J = json.loads((ROOT / "model" / "cell_map.json").read_text(encoding="utf-8"))
V = openpyxl.load_workbook(XL, data_only=True)
F = openpyxl.load_workbook(XL)
D = M.load()
KW = dict(base={}, bear=dict(case="bear"), bull=dict(case="bull"), fx1240=dict(fx=1240), fx1290=dict(fx=1290), fx1390=dict(fx=1390), fx1440=dict(fx=1440), fx9m=dict(fx=M.base(D)["fx9"]), g_dn=dict(g_adj=-.02), g_up=dict(g_adj=.02), m_dn=dict(m_adj=-.02), m_up=dict(m_adj=.02),
          nb0=dict(new_mult=0), nb3300=dict(new_mult=5), noexp=dict(expand=0), um50=dict(umat=.5), um90=dict(umat=.9), dio=dict(dio_adj=20), done_max=dict(done=float(D["dart_3q26"].set_index("key").loc["capex", "m9_2026"]) / 1e8), exp4_0=dict(exp4=0))
CL = openpyxl.utils.get_column_letter


def cell(wb, sheet, key, case="base", j=0):
    return wb[sheet][f"{CL(J['W0'] + J['CASES'][case] * J['WB'] + j)}{J['SPEC'][sheet][key]}"].value


@pytest.mark.parametrize("case", KW)
def test_value_matches_python(case):
    assert V["Cases"][f"K{J['CR'][case]}"].value == pytest.approx(M.run(d=D, **KW[case])["value"], abs=.5)


@pytest.mark.parametrize("case", ["base", "bear", "bull"])
@pytest.mark.parametrize("sheet,key,col", [("Revenue", "rev", "rev"), ("Costs", "ebit", "ebit"), ("Costs", "cogs", "cogs"), ("Costs", "sga", "sga"), ("Costs", "mat", "mat"), ("Costs", "lab", "lab"), ("CAPEX_DA", "da", "da"), ("CAPEX_DA", "tot", "capex"), ("NWC", "dn", "dnwc"), ("DCF", "fcff", "fcff")])
def test_lines_match_python(case, sheet, key, col):
    t = M.run(d=D, case=case)["tab"][col]
    for i, j in enumerate([1, 3, 4, 5, 6, 7]):
        assert cell(V, sheet, key, case, j) == pytest.approx(t.iloc[i], abs=.01)


def test_net_income_matches_python():
    r = M.run(d=D)
    assert cell(V, "Costs", "ni", j=2) == pytest.approx(r["ni26"], abs=.05)
    assert cell(V, "Costs", "ni", j=7) == pytest.approx(r["tab"].ni.iloc[-1], abs=.05)


def test_all_checks_pass():
    assert V["Checks"][f"F{J['CHK']}"].value == "모두 통과"


def test_no_errors_or_external_links():
    for ws in V:
        for row in ws.iter_rows(values_only=True):
            assert not any(isinstance(x, str) and x.startswith("#") for x in row), ws.title
    for ws in F:
        for row in ws.iter_rows(values_only=True):
            assert not any(isinstance(x, str) and x.startswith("=") and ("[" in x or "http" in x) for x in row), ws.title


def test_raw_data_has_no_formula():
    for row in F["Raw_Data"].iter_rows(values_only=True):
        assert not any(isinstance(x, str) and x.startswith("=") for x in row)


@pytest.mark.parametrize("sheet", ["Revenue", "Costs", "CAPEX_DA", "NWC", "DCF"])
def test_case_blocks_share_formulas(sheet):
    """모든 케이스 블록의 수식이 열 위치만 다르고 같은지 확인한다."""
    from openpyxl.formula.translate import Translator
    ws = F[sheet]
    for key, r in J["SPEC"][sheet].items():
        for j in range(8):
            base = ws.cell(r, J["W0"] + j)
            for b in range(1, len(J["CASES"])):
                other = ws.cell(r, J["W0"] + b * J["WB"] + j)
                if not isinstance(base.value, str):
                    assert other.value == base.value, (sheet, key, j)
                    continue
                if key.startswith("p_") or key == "sc":
                    continue
                # 케이스 블록의 절대참조($H$)를 상대참조로 바꿔 비교. Assumptions 등 공통 셀은 그대로 둔다
                rel = lambda s, col: re.sub(r"(?<![!A-Za-z$])\$([A-Z]{1,2})\$(\d+)", r"\1\2", re.sub(r"((?:Revenue|Costs|CAPEX_DA|NWC|DCF)!)\$([A-Z]{1,2})\$(\d+)", r"\1\2\3", re.sub(r"'?(Assumptions|Base_Year|Hist|Raw_Data|WACC)!(\$[A-Z]+\$\d+(?::\$[A-Z]+\$\d+)?)", lambda m: f"{m[1]}_" + m[2].replace("$", "_").replace(":", "_"), s)))
                assert Translator(rel(base.value, 0), origin=base.coordinate).translate_formula(other.coordinate) == rel(other.value, 0), (sheet, key, j, b)


def _patched(tmp_path, edits):
    p = tmp_path / XL.name
    shutil.copy(XL, p)
    wb = openpyxl.load_workbook(p)
    for sh, ref, v in edits:
        wb[sh][ref] = v
    wb.save(p)
    return recalc.values(p)


def test_changing_common_inputs_updates_everything(tmp_path):
    """공통 가정 여러 개를 바꾼 뒤 다시 계산해도 두 모델이 일치해야 한다."""
    ch = dict(price=30000, tax=.25, rf=.04, tg=.015, usd_share=.8, wage=.05, dadv=10, payout=.3, itron_p=1.0, opcash=.03, fx_lag=2 / 2, severance=20)
    d = copy.deepcopy(D)
    for k, v in ch.items():
        d["a"]["common"][k]["value"] = v
    wb = _patched(tmp_path, [("Assumptions", J["CM"][k], v) for k, v in ch.items()])
    for c in ("base", "bear", "bull", "noexp"):
        assert wb["Cases"][f"K{J['CR'][c]}"].value == pytest.approx(M.run(d=d, **KW[c])["value"], abs=.5)
    assert wb["Summary"]["C7"].value == 30000


def test_changing_yearly_and_date_inputs(tmp_path):
    import datetime as dt
    d = copy.deepcopy(D)
    d["a"]["yearly"]["g_bobbin"]["base"] = [.06] * 5
    d["a"]["yearly"]["fx"]["base"] = [1400] * 5
    d["a"]["common"]["val_date"]["value"] = "2026-11-30"
    ed = [("Assumptions", f"{c}{J['AY']['g_bobbin']}", .06) for c in "IJKLM"] + [("Assumptions", f"{c}{J['AY']['fx']}", 1400) for c in "IJKLM"] + [("Assumptions", J["CM"]["val_date"], dt.date(2026, 11, 30))]
    wb = _patched(tmp_path, ed)
    assert wb["Cases"][f"K{J['CR']['base']}"].value == pytest.approx(M.run(d=d)["value"], abs=.5)
    assert wb["Cases"][f"K{J['CR']['bear']}"].value == pytest.approx(M.run(d=d, case="bear")["value"], abs=.5)


def test_each_year_fx_is_connected(tmp_path):
    """연도별 환율을 서로 다르게 넣으면 해당 연도 매출에 반영되고 파이썬 결과와 같아야 한다."""
    d = copy.deepcopy(D)
    path = [1380, 1360, 1340, 1320, 1300]
    d["a"]["yearly"]["fx"]["base"] = path
    d["a"]["yearly"]["fx"]["bear"] = [1300, 1280, 1260, 1240, 1220]
    ed = [("Assumptions", f"{c}{J['AY']['fx']}", v) for c, v in zip("IJKLM", path)] + [("Assumptions", f"{c}{J['AY']['fx']}", v) for c, v in zip("NOPQR", d["a"]["yearly"]["fx"]["bear"])]
    wb = _patched(tmp_path, ed)
    for i, v in enumerate(path, 3):
        assert cell(wb, "Revenue", "usd", j=i) == v
    for c in ("base", "bear", "noexp", "fx1240"):
        r = M.run(d=d, **KW[c])
        assert wb["Cases"][f"K{J['CR'][c]}"].value == pytest.approx(r["value"], abs=.5)
        for i, j in enumerate([1, 3, 4, 5, 6, 7]):
            assert cell(wb, "Revenue", "rev", c, j) == pytest.approx(r["tab"].rev.iloc[i], abs=.01)
    assert wb["Cases"][f"K{J['CR']['fx1240']}"].value == pytest.approx(V["Cases"][f"K{J['CR']['fx1240']}"].value, abs=.5)


def test_expansion_spent_amount_is_not_double_counted(tmp_path):
    """기집행액과 4Q26 투자액을 바꿔도 총투자액은 계획과 같고, 1~9월 취득액은 변하지 않는다."""
    d = copy.deepcopy(D)
    d["a"]["common"]["exp_done"]["value"], d["a"]["common"]["exp_4q26"]["value"] = 50, 80
    wb = _patched(tmp_path, [("Assumptions", J["CM"]["exp_done"], 50), ("Assumptions", J["CM"]["exp_4q26"], 80)])
    assert cell(wb, "CAPEX_DA", "cum", j=7) == pytest.approx(1220)
    assert cell(wb, "CAPEX_DA", "tot", j=0) == pytest.approx(cell(V, "CAPEX_DA", "tot", j=0))
    assert sum(cell(wb, "CAPEX_DA", "exp", j=j) for j in range(3, 8)) == pytest.approx(1220 - 50 - 80)
    for c in ("base", "bear", "bull", "noexp", "nb0"):
        assert wb["Cases"][f"K{J['CR'][c]}"].value == pytest.approx(M.run(d=d, **KW[c])["value"], abs=.5)
    assert wb["Checks"][f"F{J['CHK']}"].value == "모두 통과"


def test_run_and_no_run_start_from_same_state():
    """실행과 미실행은 평가기준일까지의 현금흐름이 같고, 4Q26 차이는 남은 9일분 투자뿐이다."""
    assert cell(V, "DCF", "roll") == pytest.approx(cell(V, "DCF", "roll", "noexp"), abs=1e-6)
    diff = cell(V, "DCF", "cf", "noexp", 1) - cell(V, "DCF", "cf", "base", 1)
    assert diff == pytest.approx(60 * 9 / 92, abs=1e-6)
    assert cell(V, "DCF", "before", j=1) + cell(V, "DCF", "cf", j=1) == pytest.approx(cell(V, "DCF", "fcff", j=1))


def test_sensitivities_replace_base_value(tmp_path):
    """소송과 필요현금을 기본에 반영한 뒤에도 민감도는 대체값으로 한 번만 차감한다."""
    d = copy.deepcopy(D)
    d["a"]["common"]["itron_p"]["value"], d["a"]["common"]["opcash"]["value"] = .5, .02
    wb = _patched(tmp_path, [("Assumptions", J["CM"]["itron_p"], .5), ("Assumptions", J["CM"]["opcash"], .02)])
    assert wb["Cases"][f"K{J['CR']['base']}"].value == pytest.approx(M.run(d=d)["value"], abs=.5)
    for key, com, v in (("itron", "itron_p", 1.0), ("opc", "opcash", .05)):
        e = copy.deepcopy(d)
        e["a"]["common"][com]["value"] = v
        assert wb["Cases"][J["OS"][key]].value == pytest.approx(M.run(d=e)["value"], abs=.5)


@pytest.mark.parametrize("ref,v", [("tg", .095), ("val_date", "2027-01-05"), ("exp_done", 1200), ("itron_p", 1.5)])
def test_invalid_input_is_flagged(tmp_path, ref, v):
    import datetime as dt
    wb = _patched(tmp_path, [("Assumptions", J["CM"][ref], dt.date.fromisoformat(v) if isinstance(v, str) else v)])
    assert wb["Summary"]["C8"].value == "입력 확인" and wb["Summary"]["C11"].value == "확인 필요"


def test_irr_solves_to_zero():
    ws = V["Cases"]
    for top in J["IRR"].values():
        for c in "FGH":
            r = ws[f"{c}{top}"].value
            t0 = ws[f"B{top + 1}"].value
            npv = sum(ws[f"{c}{top + i}"].value / (1 + r) ** ((ws[f"B{top + i}"].value - t0).days / 365) for i in range(1, 6))
            assert abs(npv) < 1


def test_breakeven_by_rerun():
    """손익분기 배율을 넣고 모델을 다시 돌리면 증설 미실행 가치와 같아야 한다."""
    k = V["NewBiz"]["C30"].value
    assert M.run(d=D, new_mult=k)["value"] == pytest.approx(M.run(d=D, expand=0)["value"], abs=1)


def test_wacc_table_by_rerun():
    ws, r = V["Cases"], J["SENS"]
    for i in (1, 3, 6):
        for c in "CEG":
            assert ws[f"{c}{r + i}"].value == pytest.approx(M.run(d=D, wacc=ws[f"B{r + i}"].value, tg=ws[f"{c}{r}"].value)["value"], abs=.5)
