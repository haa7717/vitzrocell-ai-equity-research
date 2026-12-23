# 비츠로셀 (082920) 기업분석

공시 원문에서 시작해 추정, 밸류에이션, 보고서까지 이어지는 기업분석입니다. 가정을 바꾸면 결과가 다시 계산되는 Excel 모델이 중심입니다.

**투자의견 중립, 적정가치 21,200원** (2026년 12월 22일 종가 23,700원, 5개년 DCF)

| 파일 | 내용 |
|---|---|
| [Vitzrocell_Equity_Research.pdf](reports/Vitzrocell_Equity_Research.pdf) | 기업분석 보고서 6쪽 |
| [Vitzrocell_Financial_Model.xlsx](model/Vitzrocell_Financial_Model.xlsx) | 재무모델 12개 시트. Cover에서 시나리오 선택, Assumptions에서 가정 변경 |
| [Vitzrocell_Earnings_Update.pdf](reports/Vitzrocell_Earnings_Update.pdf) | 3Q26 실적 업데이트 1쪽 |

<p><img src="docs/research_p1.png" width="49%" alt="보고서 1쪽: 요약과 적정가치 변경 요인"> <img src="docs/research_p5.png" width="49%" alt="보고서 5쪽: 현금흐름할인과 민감도"></p>

## 핵심 결론

1. **환율이 가장 큰 변수입니다.** 제품 매출의 88%가 수출입니다. 환율이 50원 내리면 주당 가치가 약 1,390원 줄어듭니다.
2. **화재손실은 188억원이 아니라 23.5억원입니다.** 12월 16일 보고서의 추정을 분기보고서 주석 31로 정정했습니다. 순이익 감소의 주된 원인은 금융자산 평가손실 100억원과 외환손실 39억원입니다.
3. **1,220억원 증설은 공시 목표만으로는 가치를 낮춥니다.** 2031년 신사업 매출이 약 990억원은 되어야 투자하지 않은 경우와 가치가 같습니다.

| | 2025A | 2026E | 2027E | 2028E |
|---|---:|---:|---:|---:|
| 매출 (억원) | 2,431 | 2,950 | 2,987 | 3,271 |
| 영업이익 (억원) | 693 | 814 | 745 | 781 |
| EPS (원) | 1,266 | 1,347 | 1,366 | 1,427 |

| 시나리오 | 환율 | 주당 가치 | 기준주가 대비 |
|---|---:|---:|---:|
| 약세 | 1,250원 | 12,800원 | -46.2% |
| 기본 | 1,340원 | 21,200원 | -10.7% |
| 강세 | 1,430원 | 29,900원 | +26.1% |

## 투자의견 변경 기록

| 날짜 | 의견 | 적정가치 | 방법 | 달라진 점 |
|---|---|---:|---|---|
| 2026.07.31 | 긍정 | 35,000원 | 목표 P/E 18.5배 | 최초 분석 |
| 2026.12.16 | 중립 | 23,000원 | DCF, WACC 10.5% | 3분기 실적, 증설 계획 |
| 2026.12.23 | 중립 | 21,200원 | DCF, WACC 9.6% | 환율 반영, 화재손실 정정, 화재 할증의 중복 제거 |

이전 보고서와 코드는 [archive](archive)에 있습니다.

## 구조

```text
data/raw/*.csv          공시와 시장 데이터 (모든 행에 출처 번호)
data/assumptions.json   가정과 근거 (기본, 약세, 강세)
        │
        ├─ src/validate.py        합계, 기간, 단위, 출처 검증
        ├─ src/build_workbook.py  수식이 연결된 Excel 생성
        ├─ src/model.py           같은 계산을 파이썬으로 따로 구현
        │
model/…Financial_Model.xlsx ──  src/build_reports.py ── reports/*.pdf
        │
tests/                  Excel 결과와 파이썬 결과 대조
```

보고서의 추정치와 재무 수치는 Excel 모델의 계산 결과에서 가져옵니다.

## 실행

```bash
pip install -r requirements.txt

python src/validate.py         # 원자료 검증
python src/build_workbook.py   # Excel 생성
python src/recalc.py           # 수식 계산 (LibreOffice 필요, 또는 Excel에서 열고 저장)
python -m pytest               # 검증
python src/build_reports.py    # PDF 생성 (Noto Sans CJK KR 글꼴 필요)
```

공시 수치를 OpenDART에서 다시 받아 대조하려면 [API 키](https://opendart.fss.or.kr)가 필요합니다.

```bash
export DART_API_KEY=발급받은_키
python src/dart_collect.py --year 2026 --report 11014
```

## 검증한 것과 하지 못한 것

- 원자료 검증 42개, Excel 내부 검증 23개, 자동 테스트 69개를 통과했습니다.
- 시나리오와 민감도 17개는 Excel과 파이썬으로 각각 계산해 값이 같은지 확인했습니다.
- OpenDART 수집 코드는 API 키가 없어 실제 서버에서 실행하지 못했고, 모의 데이터로만 시험했습니다. 3Q26 수치는 DART 공시 화면에서 옮긴 뒤 합계로 대조했습니다.
- 2021~2025년 연간 수치와 비교기업 수치 일부는 S&P Global(StockAnalysis) 자료입니다.
- 원가의 환율 연동 35%, 화재 확률, 소송 손실 확률, 신사업 1년 지연은 공시되지 않아 직접 정한 가정입니다. 근거는 Assumptions 시트에 있습니다.

## 참고한 자료

- [Anthropic Financial Services](https://github.com/anthropics/financial-services): Excel 모델 점검 항목 (수식 일관성, 하드코딩, 영구가치 비중)
- [OpenDartReader](https://github.com/FinanceData/OpenDartReader): 공시 수집
- CFA Institute Research Challenge 2026 Waterloo 보고서: 보고서 구성

AI 도구를 자료 정리, 코드 작성, 문서 초안에 사용했습니다.

## English summary

Equity research on Vitzrocell (KOSDAQ 082920), a Korean lithium primary battery maker. Neutral, fair value KRW 21,200 versus a KRW 23,700 reference price, from a five-year DCF. The Excel model is fully formula-driven and is cross-checked against an independent Python implementation. Reports are in Korean.

---

취업 포트폴리오용 개인 분석이며 투자 권유가 아닙니다.
