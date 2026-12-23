"""버전별 주당 가치 변화를 기록한다.

1차 모델에서 직전 배포본까지의 단계는 archive/2026-12-23-v2/data/bridge.json의 기록을 그대로 쓰고,
직전 배포본과 이번 모델은 각 버전의 코드를 다시 실행해 비교한다.
"""
import importlib.util
import json
from pathlib import Path
import model as new

ROOT = Path(__file__).resolve().parents[1]
V2 = ROOT / "archive" / "2026-12-23-v2"


def load_old():
    spec = importlib.util.spec_from_file_location("v2_model", V2 / "src" / "model.py")
    m = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(m)
    return m


def even(m, d):
    """실행과 미실행의 주당 가치가 같아지는 2031년 신사업 매출."""
    b, n, z = (m.run(d=d, **k)["value"] for k in ({}, dict(expand=0), dict(new_mult=0)))
    return (n - z) / (b - z) * d["a"]["yearly"]["new_rev"]["base"][-1]


def main():
    old = load_old()
    do, dn = old.load(), new.load()
    val = lambda m, d, **k: m.run(d=d, **k)["value"]
    steps = json.loads((V2 / "data" / "bridge.json").read_text(encoding="utf-8"))
    assert abs(steps[-1][1] - val(old, do)) < .01
    steps[-1][0] = "직전 배포본: 계정별 운전자본"
    steps.append(["이번 모델 (기본)", val(new, dn), "연도별 환율 연결, 증설 기집행액 대사, 민감도 대체 방식은 기본 가정에서 가치를 바꾸지 않음. 가정은 조정하지 않음"])
    same = "수식 구조만 수정. 가정과 결과는 같음"
    review = [["base", "기본 주당 가치 (원)", val(old, do), same], ["bear", "약세 (원)", val(old, do, case="bear"), same], ["bull", "강세 (원)", val(old, do, case="bull"), same],
              ["noexp", "증설 미실행 (원)", val(old, do, expand=0), "4Q26 증설 60억원 중 평가기준일 이전분 약 54억원은 이미 쓴 돈이므로 미실행 케이스에서도 되돌리지 않음"],
              ["even", "증분 NPV 기준 손익분기 2031E 매출 (억원)", even(old, do), "미실행 가치가 낮아진 만큼 손익분기 매출도 낮아짐"]]
    (ROOT / "data" / "bridge.json").write_text(json.dumps(dict(steps=steps, review=review), ensure_ascii=False, indent=1), encoding="utf-8")
    p = None
    for a, v, _ in steps:
        print(f"{a:28s}{v:10,.0f}{'' if p is None else f'{v - p:+10,.0f}'}")
        p = v
    print({k: round(v, 1) for k, _, v, _ in review}, round(even(new, dn), 1))


if __name__ == "__main__":
    main()
