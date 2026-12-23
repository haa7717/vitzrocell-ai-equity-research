"""README와 보고서의 핵심 숫자가 모델과 같은지 확인한다."""
import re
import subprocess
from pathlib import Path
import openpyxl
import pytest

ROOT = Path(__file__).resolve().parents[1]
S = openpyxl.load_workbook(ROOT / "model" / "Vitzrocell_Financial_Model.xlsx", data_only=True)["Summary"]
KEY = [f"{S['C5'].value:,.0f}원", f"{S['C6'].value * 100:.1f}%", f"{S['I5'].value:,.0f}", f"{S['I6'].value:,.0f}"] + [f"{S[f'{c}{r}'].value:,.0f}" for c in "EF" for r in (15, 17, 21)]


def text(name):
    try:
        return subprocess.run(["pdftotext", "-layout", str(ROOT / "reports" / name), "-"], capture_output=True, text=True, check=True).stdout
    except FileNotFoundError:
        pytest.skip("pdftotext 없음")


@pytest.mark.parametrize("k", KEY)
def test_readme_matches_model(k):
    assert k in (ROOT / "README.md").read_text(encoding="utf-8")


@pytest.mark.parametrize("k", KEY)
def test_research_matches_model(k):
    assert k in text("Vitzrocell_Equity_Research.pdf")


def test_update_matches_model():
    t = text("Vitzrocell_Earnings_Update.pdf")
    assert KEY[0] in t and KEY[1] in t


@pytest.mark.parametrize("name", ["Vitzrocell_Equity_Research.pdf", "Vitzrocell_Earnings_Update.pdf"])
def test_no_middle_dot(name):
    assert "·" not in text(name)
