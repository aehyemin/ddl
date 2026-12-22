"""01 매핑추출 → 02 Iter0 전용 Flow1 입력. Python 3.9+, openpyxl.
python 2026-12-22_iter0_prepare.py "01_ITER0_매핑추출.xlsx" --output "02_ITER0_조회대상.xlsx"
LIMS 공통은 LIMS2 메타데이터 우선. 전용 DB Profiler 사용 필수.
"""
import argparse
import re
from collections import Counter, defaultdict
from pathlib import Path
from tempfile import TemporaryDirectory
from shutil import copyfileobj

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

HEAD=["속성명(한글)","데이터 타입","길이","원천시스템","원천스키마","원천테이블","원천칼럼(복수 허용)"]
FLOW=["No","시스템","테이블","컬럼","Column 설명","데이터값","고유값 개수"]


def clean(v):
    return "" if v is None else str(v).strip()


def system(v):
    name=clean(v).upper()
    match=re.fullmatch(r"LIMS[ _-]?([12])(?:\.0+)?",name)
    return "LIMS"+match[1] if match else name


def add(ws,values):
    ws.append(values)
    for j in range(1,len(values)+1):
        cell=ws.cell(ws._current_row,j)
        if isinstance(cell.value,str):
            cell.data_type="s"


def run(path,out):
    if out.exists() or out.suffix.lower()!=".xlsx":
        raise ValueError("기존 파일과 다른 새 .xlsx 경로를 지정하세요.")
    book=load_workbook(path,read_only=True,data_only=True)
    groups=defaultdict(list)
    missing=[]
    total=0
    try:
        rows=book["매핑추출"].values
        if list(next(rows))!=HEAD:
            raise ValueError("01 매핑추출 헤더 불일치")
        for i,values in enumerate(rows,2):
            total+=1
            name,typ,length,src,schema,t,c=values
            s=system(src)
            if not (s and clean(t) and clean(c)):
                missing.append([i,*values])
                continue
            if s not in {"LIMS1","LIMS2","MDM","EAM","EQUIS"}:
                raise ValueError(f"01의 {i}행 원천시스템 확인 필요: {s}. 버전 없는 LIMS는 임의로 통합하지 않습니다.")
            group="LIMS" if s in ("LIMS1","LIMS2") else s
            groups[group,clean(t).casefold(),clean(c).casefold()].append((i,s,values))
    finally:
        book.close()
    if not groups:
        raise ValueError("조회 가능한 키가 없습니다.")
    wb=Workbook()
    wb.remove(wb.active)
    def sheet(title,headers):
        ws=wb.create_sheet(title)
        ws.append(headers)
        ws.freeze_panes="A2"
        for c in ws[1]:
            c.font=Font(bold=True,color="FFFFFF")
            c.fill=PatternFill("solid",fgColor="24476A")
            ws.column_dimensions[c.column_letter].width=28
        return ws
    target=sheet("조회대상",FLOW)
    stats=sheet("통계",["항목","건수"])
    meta=sheet("채택정보",["No","시스템","조회 스키마","01 행",*HEAD,"원본 행 수","검토사유"])
    trace=sheet("원본대조",["No","01 행","채택",*HEAD])
    review=sheet("검토필요",["No","검토사유","01 행",*HEAD])
    omitted=sheet("키누락",["01 행",*HEAD])
    for r in missing:
        add(omitted,r)
    counts=Counter()
    reviewed=0
    for no,((family,_,_),items) in enumerate(groups.items(),1):
        systems={s for _,s,_ in items}
        logical="LIMS" if len(systems)>1 else next(iter(systems))
        preferred="LIMS2" if logical=="LIMS" else logical
        physical={"LIMS1":"LIMS"}.get(preferred,preferred)
        candidates=[item for item in items if item[1]==preferred]
        names={clean(row[0]) for _,_,row in candidates if clean(row[0])}
        chosen=next((item for item in candidates if clean(item[2][0])),candidates[0])
        idx,_,row=chosen
        reason=[]
        label=next(iter(names)) if len(names)==1 else ""
        if not names:
            reason.append("속성명 공란")
        elif len(names)>1:
            reason.append("채택 시스템 속성명 충돌")
        if len(systems)>1 and {clean(r[0]) for _,s,r in items if s=="LIMS1" and clean(r[0])} - names:
            reason.append("LIMS 버전 간 속성명 차이")
        if len({(clean(r[1]).casefold(),clean(r[2])) for _,_,r in items})>1:
            reason.append("타입·길이 차이")
        if any(clean(r[4]) and clean(r[4]).casefold()!=physical.casefold() for _,_,r in candidates):
            reason.append("원천스키마와 조회 스키마 차이")
        note=" / ".join(reason)
        add(target,[no,logical,clean(row[5]),clean(row[6]),label,None,None])
        add(meta,[no,logical,physical,idx,*row,len(items),note])
        counts[logical]+=1
        if reason:
            reviewed+=1
        for n,_,v in items:
            add(trace,[no,n,"Y" if n==idx else "N",*v])
            if reason:
                add(review,[no,note,n,*v])
    if trace.max_row-1+len(missing)!=total or target.max_row-1!=sum(counts.values()):
        raise ValueError("입출력 건수 불일치")
    numbers=[("01 입력 행",total),("키 누락 행",len(missing)),("중복 제거 행",total-len(missing)-len(groups)),("조회 대상 키",len(groups)),("검토 필요 키",reviewed)]
    numbers.extend((s+" 조회 대상 키",counts[s]) for s in ["EAM","EQUIS","MDM","LIMS1","LIMS2","LIMS"])
    numbers.extend([("물리 LIMS 조회 키",counts["LIMS1"]),("물리 LIMS2 조회 키",counts["LIMS"]+counts["LIMS2"])])
    for title,n in numbers:
        add(stats,[title,n])
        print(title,n)
    for ws in wb:
        ws.auto_filter.ref=ws.dimensions
    out.parent.mkdir(parents=True,exist_ok=True)
    with TemporaryDirectory(dir=out.parent) as tmp:
        temp=Path(tmp)/"02.xlsx"
        wb.save(temp)
        check=load_workbook(temp,read_only=True)
        try:
            if check.worksheets[0].max_row!=len(groups)+1:
                raise ValueError("저장 건수 불일치")
        finally:
            check.close()
        with temp.open("rb") as source,out.open("xb") as dest:
            copyfileobj(source,dest)
    print(out.resolve())


if __name__=="__main__":
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument("source",type=Path)
    p.add_argument("--output",type=Path,default=Path("02_ITER0_조회대상.xlsx"))
    a=p.parse_args()
    run(a.source,a.output)
