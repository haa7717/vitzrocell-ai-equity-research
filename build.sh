#!/bin/sh
# 가정 → 모델 → 계산 → 보고서 → 검증을 순서대로 실행한다.
set -e
cd "$(dirname "$0")"
python3 src/make_assumptions.py
python3 src/bridge.py
python3 src/build_workbook.py
python3 src/recalc.py
python3 src/build_reports.py
python3 -m pytest -q
