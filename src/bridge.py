"""1차 모델(archive/2026-12-23)에서 이번 모델까지 주당 가치 변화를 단계별로 다시 계산한다."""
import copy
import importlib.util
import json
from pathlib import Path
import model as new

ROOT = Path(__file__).resolve().parents[1]
spec = importlib.util.spec_from_file_location("old_model", ROOT / "archive" / "2026-12-23" / "src" / "model.py")
old = importlib.util.module_from_spec(spec)
spec.loader.exec_module(old)


def main():
    data = old.load()
    D = new.load()
    n = new.run(d=D)
    w = n["wacc"]
    steps = [("1차 모델 (2026년 12월 23일)", old.run(data=data)["value"], "WACC 9.6% 반올림, 4Q26 현금흐름 전액 가산, 화재와 소송 기대손실 차감")]
    steps.append(("WACC 반올림 제거", old.run(data=data, wacc=w)["value"], f"9.6% → {w * 100:.4f}%. 표시만 반올림하고 계산은 원래 값 사용"))
    d2 = copy.deepcopy(data)
    d2[0]["case_scalar"]["p_fire"]["base"] = 0
    d2[0]["common"]["fire_minor_p"]["value"] = 0
    steps.append(("화재 기대손실 분리", old.run(data=d2, wacc=w)["value"], "발생 확률의 근거가 약해 기본에서 빼고 민감도로 표시"))
    d2[0]["common"]["lit_p"]["value"] = 0
    o = old.run(data=d2, wacc=w)
    steps.append(("소송 기대손실 분리", o["value"], "확률 50% 가정을 빼고 청구액 전액의 영향을 민감도로 표시"))
    # 날짜 기준 할인과 순금융자산 이월
    f, per = o["forecast"], n["tab"].n.tolist()
    pv = sum(x / (1 + w) ** t for x, t in zip(f.fcff, per[1:]))
    tv = o["pv_tv"] * (1 + w) ** 4.5 / (1 + w) ** per[-1]
    s = n["share"]
    fin_inc = n["roll"] - n["tab"].fcff.iloc[0] * (1 - s)
    eq = pv + tv + o["stub"] * s / (1 + w) ** per[0] + o["stub"] * (1 - s) + fin_inc + n["reval"] - 0.0155 + o["fin"] - o["lease"] - o["pension"]
    steps.append(("기준일과 할인기간 통일", eq * 1e8 / o["shares"], "9월 말 순금융자산을 12월 22일까지 이월, 이후 9일분만 할인 대상. 할인기간을 날짜로 계산"))

    def old_nwc(r):
        t = r["tab"]
        rev = [r["rev26"]] + t.rev.tolist()[1:]
        dn = [0] + [.35 * (rev[i] - rev[i - 1]) for i in range(1, 6)]
        diff = [a - b for a, b in zip(t.dnwc, dn)]
        df = [(1 + w) ** -k for k in t.n]
        add = diff[0] * (r["share"] * df[0] + 1 - r["share"]) + sum(a * b for a, b in zip(diff[1:], df[1:]))
        return r["value"] + add * 1e8 / r["shares"]

    D1 = copy.deepcopy(D)
    D1["a"]["common"]["usd_share"]["value"] = 1.0
    steps.append(("매출, 비용, 상각비 재추정", old_nwc(new.run(d=D1)), "비용을 성격별로 나누고 재료비 71%를 달러에 연동, 원가 환율은 한 분기 시차. Innova는 캐나다달러로 환산, 열전지를 저마진 상품으로 분리, 기존 자산 상각은 분류별 잔액 소진"))
    steps.append(("수출비중과 달러비중 구분", old_nwc(n), "수출 전액을 달러로 보던 가정을 수출의 90%로 수정"))
    steps.append(("이번 모델 (기본)", n["value"], "매출 증가액 35% 방식과 4Q26 0 가정을 계정별 회전일로 대체. 선급금 연말 정산과 환율 하락에 따른 잔액 감소 반영"))
    (ROOT / "data" / "bridge.json").write_text(json.dumps(steps, ensure_ascii=False, indent=1), encoding="utf-8")
    p = None
    for a, v, _ in steps:
        print(f"{a:28s}{v:10,.0f}{'' if p is None else f'{v - p:+10,.0f}'}")
        p = v


if __name__ == "__main__":
    main()
