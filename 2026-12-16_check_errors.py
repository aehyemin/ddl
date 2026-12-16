# 2026-12-16: DB 프로파일 조회 실패 원인 집계
# 입력: db_profiled.xlsx의 Profile 시트
# 출력: 오류별 및 시스템별 실패 건수 (콘솔)
# 사용: python 2026-12-16_check_errors.py "db_profiled.xlsx 경로"
# 경로 생략 시 스크립트와 같은 폴더의 db_profiled.xlsx 사용
# 원본 수정 없음, DB 재조회 없음, openpyxl 필요
import argparse
from pathlib import Path
from collections import Counter
from openpyxl import load_workbook

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("file", nargs="?", type=Path,
                        default=Path(__file__).resolve().parent / "db_profiled.xlsx")
    args = parser.parse_args()
    wb = load_workbook(args.file, read_only=True, data_only=True)
    try:
        rows = wb["Profile"].values
        header = list(next(rows))
        s = header.index("시스템")
        e = header.index("DB 조회 오류")
        r = header.index("DB 조회 상태")
        errors, systems, statuses = Counter(), Counter(), Counter()
        for row in rows:
            status = str(row[r] or "").strip().upper()
            statuses[status or "(blank)"] += 1
            if status == "FAILED":
                error = str(row[e] or "(blank)")
                errors[error] += 1
                systems[(str(row[s] or "(blank)"), error)] += 1
        print("=== STATUS COUNTS ===")
        for k, v in statuses.most_common():
            print(k, v)
        print("\n=== 오류별 집계 ===")
        for k, v in errors.most_common():
            print(k, v)
        print("\n=== 시스템별 오류 집계 ===")
        for k, v in systems.most_common():
            print(*k, v)
        print("\nTOTAL FAILED:", sum(errors.values()))
    finally:
        wb.close()

if __name__ == "__main__":
    main()
