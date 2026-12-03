#!/usr/bin/env python3
"""입력 양식(xlsx)을 사이트용 data/ipo.csv 로 내보낸다.

사용법
    pip install openpyxl          (처음 한 번)
    python export_csv.py ipotrend-inputData.xlsx

'입력' 시트의 앞 15개 입력 칸만 내보낸다. 자동 계산 칸은 사이트가 다시 계산한다.
'(예시)'로 시작하는 종목과 종목명이 빈 줄은 건너뛴다.
"""
from __future__ import annotations

import csv
import sys
from datetime import date, datetime, time
from pathlib import Path

from openpyxl import load_workbook

SHEET = "입력"
COLUMNS = [
    "상장일", "종목명", "업종(테마)", "공모가",
    "상장당일시가", "상장일 고가", "고가 시간정보(시:분)", "상장일 당일 종가",
    "상장 다음날 시가", "상장 다음날 고가", "상장 다음날 고가 시간정보(시:분)", "상장 다음날 종가",
    "상장후전체주식수", "유통주식비율", "공모주비율",
]
RATIO_COLUMNS = ("유통주식비율", "공모주비율")   # CSV에는 36.8 처럼 퍼센트 숫자로 내보낸다
OUT = Path(__file__).resolve().parent / "data" / "ipo.csv"


def text(value) -> str:
    if value is None:
        return ""
    if isinstance(value, (datetime, date)):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, time):
        return value.strftime("%H:%M")
    if isinstance(value, float):
        return str(int(value)) if value.is_integer() else repr(round(value, 4))
    return str(value).strip()


def ratio(value) -> str:
    """비율 칸을 퍼센트 숫자 문자열로 통일한다. 0.368 · 36.8 · "36.8%" 모두 "36.8"."""
    if value is None or value == "":
        return ""
    if isinstance(value, str):
        try:
            value = float(value.replace("%", "").replace(",", "").strip())
        except ValueError:
            return value.strip()
    elif value <= 1:          # 엑셀 % 서식 칸은 0.368 로 저장된다
        value = value * 100
    return repr(round(float(value), 2)).rstrip("0").rstrip(".")


def number(row: dict, key: str):
    try:
        return float(row[key].replace(",", "")) if row[key] else None
    except ValueError:
        return None


def main() -> int:
    if len(sys.argv) != 2:
        print("사용법: python export_csv.py <입력양식.xlsx>", file=sys.stderr)
        return 2
    ws = load_workbook(sys.argv[1], data_only=True)[SHEET]
    headers = [text(c.value) for c in ws[1]]
    missing = [c for c in COLUMNS if c not in headers]
    if missing:
        print("머리글을 찾을 수 없습니다:", ", ".join(missing), file=sys.stderr)
        return 2

    rows, problems, seen = [], [], set()
    for cells in ws.iter_rows(min_row=2, values_only=True):
        row = {h: (ratio(v) if h in RATIO_COLUMNS else text(v)) for h, v in zip(headers, cells) if h in COLUMNS}
        name = row.get("종목명", "")
        if not name or name.startswith("(예시)"):
            continue
        key = (name, row["상장일"])
        if key in seen:
            problems.append(f"{name}: 같은 종목이 두 번 입력되어 건너뜀")
            continue
        seen.add(key)

        for required in ("상장일", "공모가", "업종(테마)"):
            if not row[required]:
                problems.append(f"{name}: {required} 이(가) 비어 있음")
        for high, others in (("상장일 고가", ("상장당일시가", "상장일 당일 종가")),
                             ("상장 다음날 고가", ("상장 다음날 시가", "상장 다음날 종가"))):
            h = number(row, high)
            for other in others:
                o = number(row, other)
                if h is not None and o is not None and h < o:
                    problems.append(f"{name}: {high}가 {other}보다 낮음 (입력 확인)")
        float_pct, ipo_pct = number(row, "유통주식비율"), number(row, "공모주비율")
        for label, value in (("유통주식비율", float_pct), ("공모주비율", ipo_pct)):
            if value is not None and not 0 < value <= 100:
                problems.append(f"{name}: {label} {value}% 가 0~100 범위를 벗어남 (입력 확인)")
        if float_pct is not None and ipo_pct is not None and ipo_pct > float_pct:
            problems.append(f"{name}: 공모주비율이 유통주식비율보다 큼 (입력 확인)")
        rows.append(row)

    rows.sort(key=lambda r: r["상장일"], reverse=True)
    OUT.parent.mkdir(parents=True, exist_ok=True)
    with OUT.open("w", encoding="utf-8-sig", newline="") as f:  # 엑셀에서도 한글이 깨지지 않게
        writer = csv.DictWriter(f, fieldnames=COLUMNS)
        writer.writeheader()
        writer.writerows(rows)

    print(f"종목 {len(rows)}개를 {OUT} 에 저장했습니다.")
    for msg in problems:
        print("확인 필요 -", msg, file=sys.stderr)
    return 0


if __name__ == "__main__":
    sys.exit(main())
