import sys
from pathlib import Path
import pandas as pd
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
import dart_collect
import validate


@pytest.mark.parametrize("name,ok,detail", validate.checks(), ids=lambda x: str(x)[:50])
def test_raw_data(name, ok, detail):
    assert ok, f"{name}: {detail}"


def test_to_number():
    assert dart_collect.to_number("1,234") == 1234
    assert dart_collect.to_number("(1,234)") == -1234
    assert pd.isna(dart_collect.to_number("-"))


def _fake_api():
    rows = []
    for acc, (file, key) in dart_collect.MAP.items():
        csv = pd.read_csv(dart_collect.RAW / file).set_index("key")
        if file.startswith("balance"):
            rows.append(dict(account_id=acc, sj_div="BS", thstrm_amount=str(int(csv.loc[key, "sep_2026"])), thstrm_add_amount=""))
        else:
            rows.append(dict(account_id=acc, sj_div="CIS", thstrm_amount=str(int(csv.loc[key, "q3_2026"])), thstrm_add_amount=str(int(csv.loc[key, "m9_2026"]))))
    return pd.DataFrame(rows)


def test_reconcile_matches_and_detects_error():
    api = _fake_api()
    assert dart_collect.reconcile(api).match.all()
    api.loc[0, "thstrm_amount"] = "1"
    assert not dart_collect.reconcile(api).match.all()
