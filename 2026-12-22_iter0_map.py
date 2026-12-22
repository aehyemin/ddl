"""Iter0 공통코드 후보 코드그룹명 매핑 (Python 3.9+, openpyxl).
python 2026-12-22_iter0_map.py "Iter0.xlsx" "매핑정의서" --output "Iter0_매핑결과.xlsx"
매핑정의서 폴더에는 시스템별 매핑정의서 xlsx만 둔다. 각 파일 3번째 워크시트를 읽는다.
후보 시트가 여러 개면 --sheet "시트명" 지정. 입력 원본 및 기존 출력은 덮어쓰지 않는다.
"""
import argparse
from collections import Counter, defaultdict
from pathlib import Path
from tempfile import TemporaryDirectory
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

SYSTEMS = {"eam", "lims", "equis", "mdm"}
SRC = ["원천시스템", "원천테이블", "원천칼럼(복수 허용)", "속성명(한글)"]
KEY = ["시스템", "테이블", "컬럼"]
DEST = KEY + ["코드그룹명", "코드"]
REVIEWS = ["매핑충돌", "미매핑"]


def clean(v):
    return "" if v is None else str(v).strip()


def header(v):
    return "".join(clean(v).split()).replace("컬럼", "칼럼").replace("（", "(").replace("）", ")")


def find_header(ws, fields):
    for line, row in enumerate(ws.iter_rows(values_only=True), 1):
        names = [header(v) for v in row]
        if all(header(k) in names for k in fields):
            if any(names.count(header(k)) != 1 for k in fields):
                raise ValueError(f"{ws.title} {line}행에 필수 헤더 중복")
            return line, [names.index(header(k)) for k in fields]
    return None


def key(values):
    return tuple(clean(v).casefold() for v in values)


def mapping(folder, source, output):
    lookup = defaultdict(lambda: defaultdict(list))
    files = sorted(p for p in folder.iterdir() if p.is_file() and p.suffix.lower() == ".xlsx"
                   and not p.name.startswith("~$") and p.resolve() not in (source, output))
    if not files:
        raise ValueError("매핑정의서 xlsx 파일이 없습니다.")
    seen = set()
    for path in files:
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            if len(wb.worksheets) < 3:
                raise ValueError(f"{path.name} 3번 시트 없음")
            ws = wb.worksheets[2]
            found = find_header(ws, SRC)
            if not found:
                raise ValueError(f"{path.name} / {ws.title} 필수 헤더 확인 필요 {SRC}")
            line, indices = found
            skipped = used = 0
            for n, row in enumerate(ws.iter_rows(min_row=line+1, values_only=True), line+1):
                values = [clean(row[i]) if i < len(row) else "" for i in indices]
                if not any(values):
                    continue
                k = key(values[:3])
                if not all(k) or k[0] not in SYSTEMS:
                    skipped += 1
                    continue
                seen.add(k[0])
                lookup[k][values[3]].append(f"{path.name} / {ws.title} / {n}행")
                used += 1
            print(f"{path.name} 사용 {used}행, 키 공란 또는 대상 외 {skipped}행")
        finally:
            wb.close()
    if not lookup:
        raise ValueError("유효한 매핑 키가 없습니다. 원천시스템 및 헤더를 확인하세요.")
    if seen != SYSTEMS:
        print("정의서에서 확인되지 않은 시스템", ", ".join(sorted(SYSTEMS-seen)).upper())
    return lookup


def put(cell, value):
    if isinstance(value, str) and len(value) > 32767:
        raise ValueError("검토 데이터 셀 길이 초과")
    cell.value = value
    if isinstance(value, str):
        cell.data_type = "s"


def review_sheet(wb, title, index):
    ws = wb.create_sheet(title, index)
    ws.append(KEY + ["기존 임시 코드그룹명", "후보 행 수", "원본 첫 행", "검토사유",
                     "속성명(한글) 후보", "정의서 위치 (파일 / 시트 / 행)"])
    for cell, width in zip(ws[1], [15,32,32,32,14,14,30,35,62]):
        cell.fill = PatternFill("solid", fgColor="24476A")
        cell.font = Font(color="FFFFFF", bold=True)
        ws.column_dimensions[get_column_letter(cell.column)].width = width
    ws.freeze_panes = "A2"
    return ws


def run(source, folder, output, sheet=None):
    source, folder, output = (Path(p).resolve() for p in (source, folder, output))
    if source.suffix.lower() != ".xlsx" or output.suffix.lower() != ".xlsx":
        raise ValueError("입력과 출력은 xlsx를 사용하세요.")
    if output.exists():
        raise FileExistsError("기존 파일을 보존하려면 새 출력 파일명을 지정하세요.")
    lookup = mapping(folder, source, output)
    wb = load_workbook(source)
    try:
        if set(REVIEWS).intersection(wb.sheetnames):
            raise ValueError("검토 시트가 이미 있습니다. 원본 후보 파일을 지정하세요.")
        matches = []
        for ws in ([wb[sheet]] if sheet else wb.worksheets):
            found = find_header(ws, DEST)
            if found:
                matches.append((ws, *found))
        if len(matches) != 1:
            raise ValueError("후보 시트를 하나로 특정할 수 없습니다. --sheet 로 대상 시트를 지정하세요.")
        ws, line, indices = matches[0]
        pos = wb.index(ws)
        review = {name:review_sheet(wb, name, pos+i) for i,name in enumerate(REVIEWS,1)}
        groups = {}
        counts = Counter()
        for n, row in enumerate(ws.iter_rows(min_row=line+1), line+1):
            cells = [row[i] for i in indices]
            values = [clean(c.value) for c in cells]
            if not any(values):
                continue
            k = key(values[:3])
            if k[0] and k[0] not in SYSTEMS:
                counts["범위외"] += 1
                continue
            options = lookup.get(k, {})
            names = [v for v in options if v]
            if len(names) == 1:
                put(cells[3], names[0])
                counts["매핑성공"] += 1
                continue
            category = REVIEWS[0] if names else REVIEWS[1]
            reason = ("서로 다른 속성명" if names else "후보 키 공란" if not all(k)
                      else "속성명 공란" if options else "일치하는 매핑 키 없음")
            # 코드값별 반복 행은 묶고 서로 다른 임시명은 보존한다.
            group = (category, k, values[3], n if not all(k) else None)
            if group not in groups:
                groups[group] = [values[:4], 0, n, reason, options]
            groups[group][1] += 1
            counts[category] += 1
            put(cells[3], None)
        if not sum(counts[n] for n in ("매핑성공", *REVIEWS)):
            raise ValueError("처리할 후보가 없습니다.")
        for (category, *_), (values, size, first, reason, options) in groups.items():
            target = review[category]
            for name, locations in (options.items() if options else [("", [""])]):
                for location in locations:
                    idx = target.max_row + 1
                    for col, value in enumerate(values+[size, first, reason, name, location], 1):
                        put(target.cell(idx,col), value)
        for target in review.values():
            target.auto_filter.ref = target.dimensions
        output.parent.mkdir(exist_ok=True,parents=True)
        with TemporaryDirectory(dir=output.parent) as td:
            tmp = Path(td)/"mapped.xlsx"
            wb.save(tmp)
            check = load_workbook(tmp, read_only=True)
            try:
                if check.sheetnames != wb.sheetnames or check[ws.title].max_row != ws.max_row:
                    raise ValueError("출력 검증 실패")
            finally:
                check.close()
            import shutil
            with tmp.open("rb") as inp, output.open("xb") as out:
                try:
                    shutil.copyfileobj(inp,out)
                except BaseException:
                    out.close()
                    output.unlink(missing_ok=True)
                    raise
        print("후보 행 기준", " / ".join(f"{k}={counts[k]}" for k in ["매핑성공",*REVIEWS,"범위외"]))
        print("저장", output)
    finally:
        wb.close()


if __name__ == "__main__":
    p = argparse.ArgumentParser(description="Iter0 공통코드 후보에 한글 속성명 매핑")
    p.add_argument("source")
    p.add_argument("folder")
    p.add_argument("--output",default="ITER0_공통코드후보_매핑결과.xlsx")
    p.add_argument("--sheet")
    run(**vars(p.parse_args()))
