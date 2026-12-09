from openpyxl import load_workbook
from pathlib import Path


def normalize(value):
    return str(value or "").strip().casefold()


# 1. MD 수집 제외 목록 읽기
exclude_keys = set()

for line in Path("exclude_list.md").read_text(
    encoding="utf-8-sig"
).splitlines():

    if not line.strip().startswith("|"):
        continue

    cols = line.strip().strip("|").split("|")

    if len(cols) < 2:
        continue

    system = normalize(cols[0])
    table = normalize(cols[1])

    # 헤더 및 구분선 제외
    if system in ("시스템명", "시스템"):
        continue

    if set(system) <= set("-: "):
        continue

    if system and table:
        exclude_keys.add((system, table))

# 2. 후보 엑셀 읽기
wb = load_workbook("candidates.xlsx")

matched_keys = set()
matched_count = 0

# 모든 시트 반복
for ws in wb.worksheets:

    headers = {
        str(cell.value).strip(): cell.column
        for cell in ws[1]
        if cell.value is not None
    }

    required = {
        "시스템명", "테이블명",
        "공통코드여부", "비고"
    }

    # 후보 목록이 아닌 시트는 건너뜀
    if not required.issubset(headers):
        continue

    for row in range(2, ws.max_row + 1):

        key = (
            normalize(ws.cell(
                row, headers["시스템명"]
            ).value),
            normalize(ws.cell(
                row, headers["테이블명"]
            ).value)
        )

        if key in exclude_keys:

            ws.cell(
                row, headers["공통코드여부"]
            ).value = "NO"

            ws.cell(
                row, headers["비고"]
            ).value = "공통마스터 수집 제외 대상"

            matched_keys.add(key)
            matched_count += 1

# 3. 결과 저장
wb.save("candidates_processed.xlsx")

print("제외 대상 테이블:", len(exclude_keys))
print("매칭된 테이블:", len(matched_keys))
print("NO 처리 컬럼:", matched_count)
print("미매칭 제외 테이블:",
      len(exclude_keys - matched_keys))
