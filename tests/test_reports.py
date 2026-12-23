"""README와 보고서의 핵심 숫자를 항목과 연도별로 모델과 대조한다.

숫자가 문서 어딘가에 있는지가 아니라, 해당 항목의 행에서 읽은 값이 모델의 같은 항목과 같은지 확인한다.
"""
import json
import re
import shutil
import subprocess
from pathlib import Path
import openpyxl
import pytest

ROOT = Path(__file__).resolve().parents[1]
W = openpyxl.load_workbook(ROOT / "model" / "Vitzrocell_Financial_Model.xlsx", data_only=True)
S, N, E = W["Summary"], W["NewBiz"], W["Estimates"]
YEARS = dict(zip(["2024A", "2025A", "2026E", "2027E", "2028E", "2029E", "2030E", "2031E"], "CDEFGHIJ"))
ROWS = {"매출": 15, "영업이익": 17, "순이익": 20, "EPS": 21}
fmt = lambda x: f"{x:,.0f}"
NUM = re.compile(r"\(?[+-]?\d[\d,]*(?:\.\d+)?%?\)?")
README = (ROOT / "README.md").read_text(encoding="utf-8")


def md_table(header):
    """README에서 첫 줄에 header가 들어 있는 표를 {행 이름: {열 이름: 값}}으로 읽는다."""
    lines = README.splitlines()
    i = next(k for k, x in enumerate(lines) if x.startswith("|") and header in x)
    split = lambda x: [c.strip() for c in x.strip().strip("|").split("|")]
    cols = [c.strip() for c in lines[i].strip()[1:-1].split("|")]
    out = {}
    for x in lines[i + 2:]:
        if not x.startswith("|"):
            break
        c = split(x)
        out[c[0]] = dict(zip(cols[1:], c[1:]))
    return out


def pdf_lines(name):
    if not shutil.which("pdftotext"):
        pytest.skip("pdftotext 없음")
    return subprocess.run(["pdftotext", "-layout", str(ROOT / "reports" / name), "-"], capture_output=True, text=True, check=True).stdout.split("\n")


def pdf_row(lines, label, after):
    """after가 나온 뒤 처음으로 label로 시작하는 행의 숫자 목록."""
    i = next(k for k, x in enumerate(lines) if after in x)
    row = next(x for x in lines[i:] if x.strip().startswith(label + " "))
    return NUM.findall(row.strip()[len(label):])


R, U = "Vitzrocell_Equity_Research.pdf", "Vitzrocell_Earnings_Update.pdf"


@pytest.mark.parametrize("item", ["매출", "영업이익", "EPS"])
def test_readme_forecast_table(item):
    row = next(v for k, v in md_table("2025A").items() if k.startswith(item))
    assert set(row) == {"2025A", "2026E", "2027E", "2028E"}
    for y, x in row.items():
        assert x == fmt(S[f"{YEARS[y]}{ROWS[item]}"].value), (item, y)


def test_readme_scenarios():
    t = md_table("시나리오")
    for k, c in (("약세", "I5"), ("기본", "C5"), ("강세", "I6")):
        assert t[k]["주당 가치"] == fmt(S[c].value) + "원"
        assert t[k]["기준주가 대비"] == f"{(S[c].value / S['C7'].value - 1) * 100:+.1f}%"


def test_readme_opinion_and_breakeven():
    m = re.search(r"\*\*투자의견 (\S+), 적정가치 ([\d,]+)원\*\* \(.*종가 ([\d,]+)원 대비 (\S+)%\)", README)
    assert m.groups() == (S["C8"].value, fmt(S["C5"].value), fmt(S["C7"].value), f"{S['C6'].value * 100:.1f}")
    assert re.search(r"2031년 신사업 매출이 약 ([\d,]+)억원", README)[1] == fmt(round(N["C31"].value, -1))


def test_readme_samsung_comparison():
    t = md_table("| 삼성증권 |")
    for k, r in (("매출", 15), ("영업이익", 16), ("EPS", 18)):
        row = next(v for x, v in t.items() if x.startswith(k))
        assert list(row.values()) == [fmt(E[f"E{r}"].value), fmt(E[f"F{r}"].value), f"{E[f'H{r}'].value * 100:.1f}%"]


@pytest.mark.parametrize("item", list(ROWS))
def test_research_forecast_rows(item):
    assert pdf_row(pdf_lines(R), item, "실적과 전망") == [fmt(S[f"{c}{ROWS[item]}"].value) for c in YEARS.values()]


@pytest.mark.parametrize("name", [R, U])
def test_key_box(name):
    line = next(x for x in pdf_lines(name)[:20] if x.strip().startswith(S["C8"].value) and "원" in x)
    assert NUM.findall(line) == [fmt(S["C5"].value), fmt(S["C7"].value), f"{S['C6'].value * 100:.1f}%", fmt(S["I5"].value), fmt(S["I6"].value)]


def test_research_dcf_split():
    x, d = pdf_lines(R), W["DCF"]
    j = json.loads((ROOT / "model" / "cell_map.json").read_text(encoding="utf-8"))["SPEC"]["DCF"]
    for label, k in (("할인 대상 FCFF", "cf"), ("FCFF (4Q26은 분기 전체)", "fcff")):
        assert pdf_row(x, label, "잉여현금흐름 (FCFF)") == [fmt(d[f"{c}{j[k]}"].value) for c in "IKLMNO"]


@pytest.mark.parametrize("label,cols,k", [("2026E 매출", "CD", 15), ("2026E 영업이익", "CD", 16), ("2027E 매출", "EF", 15), ("2027E 영업이익", "EF", 16), ("2027E EPS", "EF", 18)])
def test_update_forecast_rows(label, cols, k):
    nums = pdf_row(pdf_lines(U), label, "추정치 변경")
    s, m = (E[f"{c}{k}"].value for c in cols)
    assert nums[1] == fmt(m) and nums[3] == fmt(s) and nums[4] == f"{(m / s - 1) * 100:+.1f}%"


def test_update_consensus_gap():
    x = pdf_lines(U)
    for label, gap in (("매출", "-5.6%"), ("영업이익", "-7.3%"), ("순이익", "-66.7%")):
        assert pdf_row(x, label, "컨센서스 대비")[1] == gap


@pytest.mark.parametrize("name,pages", [(R, 8), (U, 1)])
def test_pages_and_no_middle_dot(name, pages):
    x = "\n".join(pdf_lines(name))
    assert x.count("\f") == pages and "·" not in x
