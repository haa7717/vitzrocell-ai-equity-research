"""OpenDartReader로 공시 재무제표를 내려받아 data/raw의 수치와 대조한다.

준비: https://opendart.fss.or.kr 에서 API 키를 발급받아 환경변수 DART_API_KEY에 저장
사용: python src/dart_collect.py --year 2026 --report 11014

report 코드: 11013 1분기, 11012 반기, 11014 3분기, 11011 사업보고서
"""
from __future__ import annotations
import argparse
import os
import sys
from pathlib import Path
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
RAW = ROOT / "data" / "raw"
STOCK_CODE = "082920"

# 공시 계정 ID -> (CSV 파일, 행 key, CSV 열, API 열)
MAP = {
    "ifrs-full_Revenue": ("dart_3q26.csv", "revenue"),
    "ifrs-full_CostOfSales": ("dart_3q26.csv", "cogs"),
    "ifrs-full_GrossProfit": ("dart_3q26.csv", "gross_profit"),
    "dart_TotalSellingGeneralAdministrativeExpenses": ("dart_3q26.csv", "sga"),
    "dart_OperatingIncomeLoss": ("dart_3q26.csv", "operating_income"),
    "ifrs-full_ProfitLossBeforeTax": ("dart_3q26.csv", "pretax"),
    "ifrs-full_ProfitLoss": ("dart_3q26.csv", "net_income"),
    "ifrs-full_CashAndCashEquivalents": ("balance_3q26.csv", "cash"),
    "ifrs-full_Assets": ("balance_3q26.csv", "total_assets"),
    "ifrs-full_Liabilities": ("balance_3q26.csv", "total_liabilities"),
    "ifrs-full_Equity": ("balance_3q26.csv", "equity"),
}


def to_number(x) -> float:
    """'1,234', '(1,234)', '-' 를 숫자로 바꾼다."""
    s = str(x).strip().replace(",", "")
    if s in ("", "-", "nan", "None"):
        return float("nan")
    if s.startswith("(") and s.endswith(")"):
        s = "-" + s[1:-1]
    return float(s)


def fetch(api_key: str, year: int, report: str) -> pd.DataFrame:
    from opendartreader import OpenDartReader

    df = OpenDartReader(api_key).finstate_all(STOCK_CODE, year, reprt_code=report, fs_div="CFS")
    if df is None or df.empty:
        raise RuntimeError(f"{year}년 {report} 연결 재무제표가 조회되지 않습니다")
    return df


def reconcile(api: pd.DataFrame) -> pd.DataFrame:
    """API 값과 CSV 값을 계정별로 비교한다. 손익은 해당 분기와 누적, 재무상태는 기말."""
    rows = []
    for account, (file, key) in MAP.items():
        csv = pd.read_csv(RAW / file).set_index("key")
        is_bs = file.startswith("balance")
        sj = ["BS"] if is_bs else ["IS", "CIS"]
        hit = api[(api.account_id == account) & api.sj_div.isin(sj)]
        pairs = [("sep_2026", "thstrm_amount")] if is_bs else [("q3_2026", "thstrm_amount"), ("m9_2026", "thstrm_add_amount")]
        for col, api_col in pairs:
            v = to_number(hit.iloc[0][api_col]) if len(hit) and api_col in hit else float("nan")
            c = float(csv.loc[key, col])
            rows.append(dict(account=account, key=key, period=col, api=v, csv=c, match=v == v and abs(v - c) < 1))
    return pd.DataFrame(rows)


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--year", type=int, default=2026)
    ap.add_argument("--report", default="11014", choices=["11013", "11012", "11014", "11011"])
    a = ap.parse_args()
    key = os.environ.get("DART_API_KEY")
    if not key:
        print("DART_API_KEY 환경변수가 없습니다. https://opendart.fss.or.kr 에서 키를 발급받으세요.", file=sys.stderr)
        return 2
    df = fetch(key, a.year, a.report)
    out = ROOT / "data" / "api" / f"finstate_{a.year}_{a.report}.csv"
    out.parent.mkdir(parents=True, exist_ok=True)
    df.to_csv(out, index=False, encoding="utf-8-sig")
    print("저장:", out)
    if (a.year, a.report) == (2026, "11014"):
        r = reconcile(df)
        print(r.to_string(index=False))
        return 0 if r.match.all() else 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
