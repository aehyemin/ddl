"""LIMS 원본 통합 02와 LIMS 전용 매핑정의서 3번 시트를 제외 전후로 비교.
python 2026-12-22_lims_compare.py 02.xlsx 매핑.xlsx 제외.xlsx --exclude-sheet 1 --output 비교.xlsx
Python 3.9+, openpyxl. DB 접속 없이 비교용 파일만 작성.
"""
import argparse
import re
from collections import Counter
from pathlib import Path
from unicodedata import normalize
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


def clean(v):
    return "" if v is None else str(v).strip()


def norm(v):
    return re.sub(r"[\s_\ufeff\u200b]+", "", normalize("NFKC",clean(v))).casefold().replace("칼럼","컬럼")


def lims(v):
    return bool(re.fullmatch(r"lims(?:[12](?:\.0+)?)?",norm(v)))


def read(path, sheet, fields):
    book=load_workbook(path,data_only=True)
    try:
        ws=book.worksheets[int(sheet)-1] if str(sheet).isdigit() and int(sheet)>0 else book[sheet]
        rows=enumerate(ws.values,1)
        for line,row in rows:
            heads=list(map(norm,row))
            indices=[[i for i,h in enumerate(heads) if h and h in set(map(norm,aliases))] for aliases in fields]
            if all(indices):
                if any(len(group)!=1 for group in indices):
                    raise ValueError(f"{ws.title} {line}행 헤더 중복. 열 이름을 확인하세요.")
                break
        else:
            raise ValueError(f"{ws.title} 헤더 확인 필요 {fields}")
        cols=[group[0] for group in indices]
        print(path.name,ws.title,line,"행",*[get_column_letter(i+1) for i in cols])
        merged={}
        for area in ws.merged_cells.ranges:
            j=area.min_col-1
            if area.min_col==area.max_col and j in cols and area.min_row>line:
                value=clean(ws.cell(area.min_row,j+1).value)
                for n in range(area.min_row+1,area.max_row+1):
                    merged[n,j]=value
        for n,row in rows:
            if any(clean(cell) for cell in row):
                yield n,[merged.get((n,j),clean(row[j])) for j in cols]
    finally:
        book.close()


def export(book,title,heads,rows):
    ws=book.create_sheet(title)
    ws.append(heads)
    for c in ws[1]:
        c.font=Font(bold=True,color="FFFFFF")
        c.fill=PatternFill("solid",fgColor="24476A")
        ws.column_dimensions[c.column_letter].width=36
    for idx,row in enumerate(rows,2):
        ws.append(row)
        for j in range(1,len(row)+1):
            c=ws.cell(idx,j)
            if isinstance(c.value,str):
                c.data_type="s"
    ws.freeze_panes="A2"
    ws.auto_filter.ref=ws.dimensions


def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument("source",type=Path)
    p.add_argument("mapping",type=Path)
    p.add_argument("exclude",type=Path)
    p.add_argument("--exclude-sheet",default="1")
    p.add_argument("--table-header")
    p.add_argument("--system-header")
    p.add_argument("--lims-only",action="store_true",help="제외 목록의 모든 행이 LIMS 전용일 때만 지정")
    p.add_argument("--output",type=Path,default=Path("LIMS_제외전후비교.xlsx"))
    a=p.parse_args()
    if a.output.exists() or a.output.suffix.lower()!=".xlsx":
        p.error("새 .xlsx 경로를 지정하세요.")
    missing=[]
    def pairs(path,sheet,fields,label):
        result={}
        valid=0
        for n,(t,c) in read(path,sheet,fields):
            if not t or not c:
                missing.append([label,n,t,c])
                continue
            valid+=1
            result.setdefault((t.casefold(),c.casefold()),(t,c))
        if not result:
            p.error(label+" 유효 키 없음")
        return result,valid
    orig,total=pairs(a.source,1,[["테이블"],["컬럼"]],"02")
    mapping,valid=pairs(a.mapping,3,[["원천테이블"],["원천칼럼(복수 허용)","원천칼럼"]],"매핑")
    table=[a.table_header] if a.table_header else ["테이블","테이블명","table","table name","원천테이블"]
    system=[a.system_header] if a.system_header else ["시스템","시스템명","system","system name","schema","schema name","원천시스템"]
    excluded={}
    for n,row in read(a.exclude,a.exclude_sheet,[table] if a.lims_only else [table,system]):
        if not a.lims_only and not lims(row[1]):
            if not row[1]:
                missing.append(["제외 목록 시스템 공란",n,row[0],""])
            continue
        if row[0]:
            excluded[row[0].casefold()]=row[0]
        else:
            missing.append(["제외 목록",n,"",""])
    if not excluded:
        p.error("유효한 LIMS 제외 테이블 없음. 시트와 시스템 표기를 확인하세요.")
    o=set(orig)
    m=set(mapping)
    removed={k for k in m if k[0] in excluded}
    kept=m-removed
    def stats(keys):
        return [len({t for t,c in keys}),len(keys),len(keys&o),len(keys-o),len(o-keys),f"{len(keys&o)/len(o):.2%}"]
    heads=["기준","테이블 수","고유 키","원본과 일치","매핑에만 존재","원본에만 존재","원본 포함률"]
    rows=[["제외 전",*stats(m)],["제외 후",*stats(kept)]]
    for r in [heads,*rows]:
        print(*r,sep=" / ")
    print(f"원본 {len(o)}개 / 매핑 유효 {valid}행 / 매핑 중복 {valid-len(m)}행 / 제외 {len(removed)}키 / 제외 중 원본 일치 {len(removed&o)}키")
    if not removed:
        print("주의: 매핑에 일치하는 제외 테이블이 없습니다. 테이블 표기를 확인하세요.")
    book=Workbook()
    book.remove(book.active)
    export(book,"비교요약",heads,rows)
    export(book,"집계",["항목","건수"],[["원본 고유 키",len(o)],["매핑 유효 행",valid],["매핑 중복 행",valid-len(m)],["매핑 키 누락 행",sum(r[0]=="매핑" for r in missing)],["제외 고유 테이블",len(excluded)],["제외 고유 키",len(removed)],["제외 중 원본 일치 키",len(removed&o)]])
    for title,keys in [("매핑에만존재",kept-o),("원본에만존재",o-kept),("제외된키",removed),("제외후일치",kept&o)]:
        export(book,title,["테이블","컬럼","제외 목록 해당","원본 존재"],[(*orig.get(k,mapping.get(k)),"Y" if k[0] in excluded else "N","Y" if k in o else "N") for k in sorted(keys)])
    left=Counter(k[0] for k in o)
    right=Counter(k[0] for k in m)
    export(book,"제외목록대조",["제외 테이블","원본 키","매핑 키"],[(excluded[t],left[t],right[t]) for t in sorted(excluded)])
    export(book,"키누락",["구분","행","테이블","컬럼"],missing)
    a.output.parent.mkdir(parents=True,exist_ok=True)
    with a.output.open("xb") as fp:
        book.save(fp)
    print(a.output.resolve())


if __name__=="__main__":
    main()
