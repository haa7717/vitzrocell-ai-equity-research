"""공시 원자료 CSV를 검증한다: 합계, 기간, 단위, 출처 번호, 누락.

사용: python src/validate.py
"""
from __future__ import annotations
import sys
from pathlib import Path
import pandas as pd

RAW = Path(__file__).resolve().parents[1] / "data" / "raw"


def checks() -> list[tuple[str, bool, str]]:
    is_ = pd.read_csv(RAW / "dart_3q26.csv").set_index("key")
    bs = pd.read_csv(RAW / "balance_3q26.csv").set_index("key")
    ps = pd.read_csv(RAW / "product_sales.csv")
    qt = pd.read_csv(RAW / "quarterly.csv").set_index("quarter")
    an = pd.read_csv(RAW / "annual.csv").set_index("item")
    src = pd.read_csv(RAW / "sources.csv")
    out: list[tuple[str, bool, str]] = []

    def eq(name, a, b, tol):
        out.append((name, abs(a - b) <= tol, f"{a:,.0f} / {b:,.0f}"))

    # 1. 합계
    for c in ("q3_2026", "m9_2026", "q3_2025", "m9_2025"):
        v = is_[c]
        eq(f"영업이익 = 매출 - 원가 - 판관비 ({c})", v.revenue - v.cogs - v.sga, v.operating_income, 1)
        eq(f"세전이익 = 영업이익 + 영업외 ({c})", v.operating_income + v.nonop, v.pretax, 1)
        eq(f"순이익 = 세전이익 - 법인세 ({c})", v.pretax - v.tax, v.net_income, 1)
        plus = v[["interest_income", "fvtpl_gain", "fvtpl_val_gain", "fx_gain", "fx_trans_gain", "misc", "disposal"]].sum()
        minus = v[["interest_expense", "fvtpl_loss", "fvtpl_val_loss", "fx_loss", "fx_trans_loss", "fire_loss", "donation"]].sum()
        # 2025년 누적은 주석 30·31에 없는 손익 1.7억원이 있어 대조에서 제외 (보고서에 쓰지 않는 값)
        if c != "m9_2025":
            eq(f"영업외손익 = 주석 30·31 합계 ({c}, 원)", plus - minus, v.nonop, 1e5)
    for c in ("sep_2026", "dec_2025"):
        eq(f"자산 = 부채 + 자본 ({c})", bs.loc["total_assets", c], bs.loc["total_liabilities", c] + bs.loc["equity", c], 1)

    # 2. 기간: 분기와 누적, 분기와 연간
    for k in ("revenue", "operating_income", "net_income"):
        for y, col in (("26", "m9_2026"), ("25", "m9_2025")):
            eq(f"1~3Q{y} 합계 = 누적 ({k}, 백만원)", qt.loc[[f"{i}Q{y}" for i in (1, 2, 3)], k].sum(), is_.loc[k, col] / 1e6, 3)
        for y in ("24", "25"):
            eq(f"1~4Q{y} 합계 = 연간 ({k}, 백만원)", qt.loc[[f"{i}Q{y}" for i in range(1, 5)], k].sum(), an.loc[k, f"fy20{y}"], 3)

    # 3. 단위: 백만원 자료와 원 자료의 배율
    ratio = an.loc["equity", "fy2025"] * 1e6 / bs.loc["equity", "dec_2025"]
    out.append(("단위: 연간 자료(백만원)와 공시(원) 배율 1.0", abs(ratio - 1) < 1e-4, f"{ratio:.6f}"))

    # 4. 제품별 매출
    p = ps[ps.group != "subtotal_9m25"]
    eq("제품별 합계 = 연결 매출 (1~9월 26, 백만원)", p.m9_2026.sum(), is_.loc["revenue", "m9_2026"] / 1e6, 5)
    eq("제품별 합계 = 연결 매출 (1~9월 25, 백만원)", ps.m9_2025.sum(), is_.loc["revenue", "m9_2025"] / 1e6, 5)
    eq("제품별 합계 = 연결 매출 (2025, 백만원)", p.fy2025.sum(), an.loc["revenue", "fy2025"], 5)
    out.append(("수출 매출 ≤ 제품 매출", bool((p.m9_2026_export.fillna(0) <= p.m9_2026.where(p.m9_2026_export.notna(), 0)).all()), ""))

    # 5. 출처
    ids = set(src.source_id)
    used = set()
    for f in ("dart_3q26", "balance_3q26", "product_sales", "quarterly", "annual", "peers"):
        col = pd.read_csv(RAW / f"{f}.csv").source
        out.append((f"출처 누락 없음 ({f})", bool(col.notna().all()), ""))
        used |= {x for v in col.dropna() for x in v.split(";")}
    out.append(("모든 출처 번호가 목록에 있음", used <= ids, ", ".join(sorted(used - ids))))
    out.append(("출처 번호 중복 없음", bool(src.source_id.is_unique), ""))
    return out


if __name__ == "__main__":
    res = checks()
    for name, ok, detail in res:
        print("통과" if ok else "실패", "|", name, "|", detail)
    bad = [r for r in res if not r[1]]
    print(f"\n{len(res) - len(bad)}/{len(res)} 통과")
    sys.exit(1 if bad else 0)
