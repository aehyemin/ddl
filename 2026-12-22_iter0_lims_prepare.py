"""매핑정의서 3번 시트 → Iter1 Flow 1의 LIMS 전용 입력.
python 2026-12-22_iter0_lims_prepare.py "매핑정의서.xlsx" [--start-no 1]
"""
import argparse
from pathlib import Path
from tempfile import TemporaryDirectory
from shutil import copyfileobj

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

FIELDS = ["원천테이블", "원천칼럼(복수 허용)", "속성명(한글)"]
HEADERS = ["No","시스템","테이블","컬럼","Column 설명","데이터값","고유값 개수"]


def clean(v):
    return "" if v is None else str(v).strip()


def norm(v):
    s = clean(v).replace("\ufeff","").replace("\u200b","").replace("컬럼","칼럼")
    return "".join(s.split()).replace("（","(").replace("）",")")


def read_map(path):
    wb = load_workbook(path, data_only=True)
    groups, missing = {}, []
    blank_system = renamed = 0
    try:
        if len(wb.worksheets)<3:
            raise ValueError("매핑정의서의 세 번째 워크시트가 없습니다.")
        ws = wb.worksheets[2]
        rows = enumerate(ws.iter_rows(values_only=True), 1)
        for header_row, row in rows:
            names = [norm(x) for x in row]
            if all(norm(k) in names for k in FIELDS):
                if any(names.count(norm(k))!=1 for k in FIELDS):
                    raise ValueError("매핑정의서의 필수 헤더가 중복됩니다.")
                indices = [names.index(norm(k)) for k in FIELDS]
                sys_index = names.index("원천시스템") if "원천시스템" in names else None
                break
        else:
            raise ValueError(f"{ws.title}에서 필수 헤더를 확인하세요. {FIELDS}")
        # Only expand explicit vertical Excel merges. Never infer a key from a previous unmerged row.
        merged = {}
        for area in ws.merged_cells.ranges:
            if area.min_col != area.max_col or area.min_row <= header_row:
                continue
            idx = area.min_col - 1
            if idx in indices:
                value = clean(ws.cell(area.min_row, area.min_col).value)
                for n in range(area.min_row+1, area.max_row+1):
                    merged[n,idx] = value
        for n,row in rows:
            sys = clean(row[sys_index]) if sys_index is not None else ""
            if not any(clean(row[i]) for i in indices) and not sys:
                continue
            table,col,name = [merged.get((n,i),clean(row[i])) for i in indices]
            if not table or not col:
                missing.append([n,"LIMS",table,col,name,"원천테이블 또는 칼럼 공란"])
                continue
            if not sys:
                blank_system += 1
            elif sys.casefold() != "lims":
                renamed += 1
            k = (table.casefold(),col.casefold())
            groups.setdefault(k,[]).append((n,table,col,name))
        print(f"입력 시트 {ws.title}, 시스템 LIMS 고정 / 원천시스템 공란 포함 {blank_system}행 / 다른 표기 통합 {renamed}행 (중복 제거 전)")
    finally:
        wb.close()
    if not groups:
        raise ValueError("조회 가능한 LIMS 키가 없습니다. 원천테이블 및 칼럼 값을 확인하세요.")
    return groups,missing


def append(ws, values):
    ws.append(values)
    for i,value in enumerate(values,1):
        if isinstance(value,str) and value.startswith(("=", "#")):
            ws.cell(ws.max_row,i).data_type="s"


def prepare(path,output,start):
    if output.exists() or output.suffix.lower()!=".xlsx":
        raise ValueError("기존 파일과 다른 새 xlsx 출력 경로를 지정하세요.")
    if start<1:
        raise ValueError("--start-no는 1 이상이어야 합니다.")
    groups,missing=read_map(path)
    wb=Workbook()
    data=wb.active
    data.title="조회대상"
    conflict=wb.create_sheet("매핑충돌")
    blank=wb.create_sheet("미매핑")
    append(data,HEADERS)
    for ws in (conflict,blank):
        append(ws,["정의서 행","원천시스템","원천테이블","원천칼럼","속성명(한글)","사유"])
    for row in missing:
        append(blank,row)
    conflicts=unnamed=0
    for no,entries in enumerate(groups.values(),start):
        _,table,col,_=entries[0]
        names={v for _,_,_,v in entries if v}
        label=next(iter(names)) if len(names)==1 else ""
        append(data,[no,"LIMS",table,col,label,None,None])
        if not label:
            conflicts+=int(bool(names))
            unnamed+=int(not names)
            for n,t,c,v in entries:
                append(conflict if names else blank,[n,"LIMS",t,c,v,"속성명 충돌" if names else "속성명 공란"])
    for ws in wb:
        ws.freeze_panes="A2"
        ws.auto_filter.ref=ws.dimensions
        for i,cell in enumerate(ws[1],1):
            cell.font=Font(bold=True,color="FFFFFF")
            cell.fill=PatternFill("solid",fgColor="24476A")
            ws.column_dimensions[get_column_letter(i)].width=[14,18,36,36,42,34,18][i-1]
    output.parent.mkdir(parents=True,exist_ok=True)
    with TemporaryDirectory(dir=output.parent) as tmp:
        temp=Path(tmp)/"02.xlsx"
        wb.save(temp)
        wb.close()
        check=load_workbook(temp,read_only=True)
        try:
            if check.worksheets[0].max_row!=len(groups)+1 or list(next(check.worksheets[0].values))!=HEADERS:
                raise ValueError("02 저장 검증 실패")
        finally:
            check.close()
        with temp.open("rb") as inp,output.open("xb") as out:
            try:
                copyfileobj(inp,out)
            except BaseException:
                out.close()
                output.unlink(missing_ok=True)
                raise
    print(f"저장 {output} / 조회대상 {len(groups)}개 / 속성명 충돌 {conflicts}개 / 속성명 없음 {unnamed}개 / 키 누락 {len(missing)}행")


if __name__=="__main__":
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("mapping",type=Path)
    parser.add_argument("--output",type=Path,default=Path("ITER0_LIMS_RE/02_ITER0_LIMS_조회대상.xlsx"))
    parser.add_argument("--start-no",type=int,default=1)
    args=parser.parse_args()
    prepare(args.mapping,args.output,args.start_no)
