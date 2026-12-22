"""원본 2번 시트에서 Iteration 0의 LIMS 버전별 전용 테이블 / 컬럼 출력.
python 2026-12-22_iter0_lims_diff.py "원본파일.xlsx"
필요 패키지 openpyxl. 원본을 저장하거나 DB에 접속하지 않습니다.
"""
import argparse
import re
import unicodedata
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

SOURCE = ["Iteration", "Schema", "Table", "Column"]


def clean(v):
    return "" if v is None else str(v).strip()


def norm(v):
    s=clean(v).replace("\ufeff","").replace("\u200b","").replace("컬럼","칼럼")
    return "".join(s.split()).casefold().replace("（","(").replace("）",")")


def token(value):
    text = unicodedata.normalize("NFKC", clean(value))
    return "".join(c for c in text.casefold() if not c.isspace() and unicodedata.category(c)!="Cf")


def iteration_zero(value):
    # Excel 사용자 지정 표시 형식으로 보이는 Iteration 0의 저장값이 숫자 0일 수 있다.
    return bool(re.fullmatch(r"(?:(?:iteration|itertaion|iter)[_-]?)?0(?:[.]0+)?", token(value)))


def version_of(value):
    match = re.fullmatch(r"lims[_-]?([12])(?:[.]0+)?", token(value))
    return int(match[1]) if match else None


def records(path, number, fields):
    book=load_workbook(path, data_only=True)
    try:
        if len(book.worksheets)<number:
            raise ValueError(f"{path.name}에 {number}번 워크시트가 없습니다.")
        sheet=book.worksheets[number-1]
        rows=enumerate(sheet.iter_rows(values_only=True),1)
        for header,row in rows:
            names=[norm(v) for v in row]
            names=["iteration" if v=="itertaion" else v for v in names]
            matches=[[i for i,n in enumerate(names) if n==norm(field)] for field in fields]
            if all(matches):
                if any(len(m)!=1 for m in matches):
                    raise ValueError(f"{sheet.title} {header}행 필수 헤더 중복. 대상 열을 확인하세요.")
                indices=[m[0] for m in matches]
                print(f"{number}번 시트 {sheet.title!r}, 헤더 {header}행", " ".join(
                    f"{k}={get_column_letter(j+1)}" for k,j in zip(fields,indices)))
                break
        else:
            raise ValueError(f"{path.name} {number}번 시트 필수 헤더 확인 필요 {fields}")
        # 실제 세로 병합 범위만 확장한다. 빈 독립 셀은 임의로 채우지 않는다.
        merged={}
        for area in sheet.merged_cells.ranges:
            idx=area.min_col-1
            if area.min_col!=area.max_col or idx not in indices or area.min_row<=header:
                continue
            value=clean(sheet.cell(area.min_row,area.min_col).value)
            for n in range(area.min_row+1,area.max_row+1):
                merged[n,idx]=value
        for n,row in rows:
            if not any(clean(row[i]) for i in indices):
                continue
            yield n,[merged.get((n,i),clean(row[i])) for i in indices]
    finally:
        book.close()


def key(table,column):
    return table.casefold(),column.casefold()



def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path)
    args = parser.parse_args()
    data = {1: {}, 2: {}}
    missing = 0
    for _, (it, schema, table, col) in records(args.source, 2, SOURCE):
        version = version_of(schema)
        if not version or not iteration_zero(it):
            continue
        if not table or not col:
            missing += 1
            continue
        data[version].setdefault(key(table, col), (table, col))

    if missing:
        print(f"테이블 또는 컬럼 공란 {missing}행 제외")
    for version in data:
        if not data[version]:
            parser.error(f"LIMS{version}.0 유효 키가 없어 비교를 중단합니다. Iteration과 Schema를 확인하세요.")
    for a, b in [(1, 2), (2, 1)]:
        diff = data[a].keys() - data[b].keys()
        print(f"\nLIMS{a}.0 ONLY ({len(diff)})")
        for k in sorted(diff):
            print(*data[a][k], sep=" / ")


if __name__ == "__main__":
    main()
