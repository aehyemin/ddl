"""Python 3.9+ / openpyxl. Iter0 매핑정의서 전용 폴더에서 3번째 시트의 7개 열 통합.
python 2026-12-22_iter0_extract.py "매핑정의서" --output "01_ITER0_매핑추출.xlsx"
수식은 Excel에 저장된 계산 결과를 읽는다. 실행 전 수식을 계산하고 저장한다.
"""
import argparse
import re
from collections import Counter
from pathlib import Path
from tempfile import TemporaryDirectory
from shutil import copyfileobj
from unicodedata import normalize

from openpyxl import load_workbook, Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

HEAD = ["속성명(한글)", "데이터 타입", "길이", "원천시스템", "원천스키마", "원천테이블", "원천칼럼(복수 허용)"]


def compact(value):
    return "" if value is None else re.sub(r"[\s\u200b\ufeff]", "", str(value))


def header(value):
    name = normalize("NFKC", compact(value)).replace("컬럼", "칼럼").casefold()
    return {"테이터타입":"데이터타입", "datatype":"데이터타입",
            "length":"길이", "원천칼럼":"원천칼럼(복수허용)"}.get(name, name)


def find_header(ws):
    for n, row in enumerate(ws.values, 1):
        names = list(map(header, row))
        required = list(map(header, HEAD))
        if all(h in names for h in required):
            duplicate = [h for h in required if names.count(h) > 1]
            if duplicate:
                raise ValueError(f"{n}행 헤더 중복 {duplicate}")
            return n, [names.index(h)+1 for h in required]
    raise ValueError(f"3번 시트에서 필수 헤더를 찾지 못했습니다. {HEAD}")


def append(ws, values, title=False):
    cells = []
    for value in values:
        c = WriteOnlyCell(ws, value=value)
        if isinstance(value, str):
            c.data_type = "s"
        if title:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="234669")
        cells.append(c)
    ws.append(cells)


def extract(path, out):
    book = load_workbook(path, data_only=True, keep_links=False)
    try:
        if len(book.worksheets) < 3:
            raise ValueError("3번 워크시트 없음")
        ws = book.worksheets[2]
        start, cols = find_header(ws)
        merged = {}
        for area in ws.merged_cells.ranges:
            j = area.min_col
            if j == area.max_col and j in cols and area.min_row > start:
                for n in range(area.min_row+1, area.max_row+1):
                    merged[n,j] = area.min_row
        counts = Counter()
        for n in range(start+1, ws.max_row+1):
            raw = [ws.cell(n,j).value for j in cols]
            if not any(map(compact, raw)):
                continue
            # 원천스키마는 식별키가 아니다. 세 키가 원본에서 모두 비면 병합값을 상속하지 않는다.
            if not any(compact(raw[j]) for j in (3, 5, 6)):
                counts["excluded"] += 1
                continue
            values = [ws.cell(merged.get((n,j),n),j).value for j in cols]
            if list(map(header, values)) == list(map(header, HEAD)):
                continue
            source = list(map(compact, values[3:]))
            if not (source[0] and source[2] and source[3]):
                counts["partial"] += 1
            append(out, values)
            counts["kept"] += 1
        print(f"{path.name} / {ws.title} / 헤더 {start}행 / 추출 {counts['kept']} / 시스템·테이블·칼럼 모두 공란 제외 {counts['excluded']} / 유지 중 시스템·테이블·칼럼 일부 누락 {counts['partial']}", flush=True)
        return counts
    finally:
        book.close()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("folder", type=Path)
    parser.add_argument("--output", type=Path, default=Path("01_ITER0_매핑추출.xlsx"))
    args = parser.parse_args()
    dest = args.output.resolve()
    if not args.folder.is_dir():
        parser.error("매핑정의서 폴더 경로를 확인하세요.")
    if dest.exists() or dest.suffix.lower() != ".xlsx":
        parser.error("기존 파일과 다른 새 .xlsx 출력 경로를 지정하세요.")
    files = sorted((p for p in args.folder.iterdir() if p.is_file() and
                    p.suffix.lower() in {".xlsx",".xlsm"} and not p.name.startswith("~$")),
                   key=lambda p:p.name.casefold())
    if not files:
        parser.error("입력 폴더에 xlsx 또는 xlsm 파일이 없습니다.")
    if len(files) != 4:
        print(f"주의: 입력 파일 {len(files)}개. 정의서만 있는 폴더인지 확인하세요.")
    wb = Workbook(write_only=True)
    ws = wb.create_sheet("매핑추출")
    ws.freeze_panes = "A2"
    for j,width in enumerate([36,20,14,20,20,36,38],1):
        ws.column_dimensions[get_column_letter(j)].width = width
    append(ws, HEAD, True)
    totals = Counter()
    dest.parent.mkdir(parents=True,exist_ok=True)
    with TemporaryDirectory(dir=dest.parent) as folder:
        tmp = Path(folder)/"extract.xlsx"
        try:
            for path in files:
                totals.update(extract(path, ws))
        except Exception as exc:
            ws.close()
            wb.close()
            parser.error(f"{path.name} 처리 실패. {exc}")
        if totals["kept"] >= 1048576:
            ws.close()
            parser.error("추출 행이 엑셀 한 시트의 최대 행 수를 초과했습니다.")
        ws.auto_filter.ref = f"A1:G{totals['kept']+1}"
        wb.save(tmp)
        check = load_workbook(tmp, read_only=True)
        try:
            rows = check.worksheets[0].values
            if list(next(rows)) != HEAD or sum(1 for _ in rows) != totals["kept"]:
                raise ValueError("출력 행 수 또는 헤더 검증 실패")
        finally:
            check.close()
        with dest.open("xb") as target, tmp.open("rb") as src:
            copyfileobj(src, target)
    print(f"합계 {len(files)}개 파일 / 추출 {totals['kept']}행 / 시스템·테이블·칼럼 모두 공란 제외 {totals['excluded']}행 / 유지 중 시스템·테이블·칼럼 일부 누락 {totals['partial']}행")
    print(dest)


if __name__ == "__main__":
    main()
