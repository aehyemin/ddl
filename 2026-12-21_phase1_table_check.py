# Compare ITER1 merged metadata with separate Phase 1 Table List Excel.
# python 2026-12-21_phase1_table_check.py "ITER1_취합.xlsx" "phase1_table_list.xlsx" --output "ITER1_정합성.xlsx"
import argparse
import re
from collections import Counter, defaultdict
from pathlib import Path
from zipfile import ZipFile
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

ALIASES={
    "system":{"schema","schemaname","system","systemname","시스템","시스템명"},
    "table":{"table","tablename","테이블","테이블명"},
    "iteration":{"iteration","iteration구분","iter","iterationno"},
    "column":{"column","columnname","컬럼","컬럼명"},
    "owner":{"시스템담당자","owner"},
    "rowcounts":{"rowcounts","rowcount"},
    "space":{"totalspace_gb","totalspacegb"},
    "mega":{"mega과제해당여부","mega과제해당여부-","mega과제해당여부--"},
}

def norm(x):
    return re.sub(r"\s+","",str(x or "")).casefold()

def blank(x):
    return x is None or isinstance(x,str) and not x.strip()

def find_header(ws, require_column, forced=None):
    required=["system","table","iteration"]+(["column"] if require_column else [])
    for row in [forced] if forced else range(1,min(10,ws.max_row)+1):
        if row>ws.max_row: continue
        headers=[norm(c.value) for c in ws[row]]
        mapping={}
        for field,aliases in ALIASES.items():
            hits=[i for i,h in enumerate(headers,1) if h in aliases]
            if len(hits)==1:
                mapping[field]=hits[0]
        if all(k in mapping for k in required):
            return row,mapping
    return None

def select_sheet(wb,spec,require_column,forced):
    if spec:
        if spec in wb.sheetnames:
            ws=wb[spec]
        elif spec.isdecimal() and 1<=int(spec)<=len(wb.worksheets):
            ws=wb.worksheets[int(spec)-1]
        else:
            raise ValueError(f"시트 없음: {spec}")
        h=find_header(ws,require_column,forced)
        if h is None:
            raise ValueError(f"{ws.title}: 시스템/테이블/Iteration 헤더 확인 필요")
        return ws,*h
    hits=[(ws,h) for ws in wb.worksheets if (h:=find_header(ws,require_column,forced)) is not None]
    if len(hits)!=1:
        raise ValueError("시트 자동 선택 실패. --list-sheet 또는 --merge-sheet 지정: "+", ".join(ws.title for ws,_ in hits))
    return hits[0][0],*hits[0][1]

def effective(ws,r,c,merges):
    if c is None: return None
    v=ws.cell(r,c).value
    if v is not None: return v
    for area in merges:
        if area.min_row<=r<=area.max_row and area.min_col<=c<=area.max_col:
            return ws.cell(area.min_row,area.min_col).value
    return None

def iter_one(value):
    return re.sub(r"[\s_-]+","",str(value or "")).casefold() in ("iteration1","iter1","1","1.0")

def table_key(system,table,case_sensitive,erp_as_sap):
    if blank(system) or blank(table):
        raise ValueError("시스템/테이블 공란")
    def norm_sys(v):
        v=str(v).strip()
        if erp_as_sap and v.casefold()=="erp": v="SAP"
        return v if case_sensitive else v.casefold()
    sy=norm_sys(system)
    tab=str(table).strip()
    parts=tab.split(".")
    if len(parts)==2:
        if norm_sys(parts[0])!=sy or not parts[1].strip():
            raise ValueError("시스템과 테이블 스키마 불일치")
        tab=parts[1].strip()
    elif len(parts)!=1:
        raise ValueError("테이블명 형식 확인 필요")
    return sy,tab if case_sensitive else tab.casefold()

def read_book(path,spec,required_column,forced,case_sensitive,erp_as_sap):
    wb=load_workbook(path,data_only=True)
    try:
        ws,header,mapping=select_sheet(wb,spec,required_column,forced)
        merges=list(ws.merged_cells.ranges)
        records=defaultdict(list); errors=[]; stats=Counter()
        for i in range(header+1,ws.max_row+1):
            if all(blank(c.value) for c in ws[i]): continue
            stats["전체 데이터 행"]+=1
            data={f:effective(ws,i,mapping.get(f),merges) for f in ALIASES}
            if not iter_one(data["iteration"]):
                stats["Iteration 1 외(공란 포함)"]+=1;continue
            stats["Iteration 1 행"]+=1
            try:
                k=table_key(data["system"],data["table"],case_sensitive,erp_as_sap)
                if required_column and blank(data["column"]):
                    raise ValueError("컬럼 공란")
            except ValueError as e:
                errors.append([path.name,ws.title,i,data["system"],data["table"],data["column"],str(e)])
                continue
            records[k].append({**data,"row":i})
        return records,errors,stats,ws.title
    finally:
        wb.close()

def new_sheet(w,name,headers,rows):
    ws=w.create_sheet(name)
    ws.append(headers)
    for c in ws[1]:
        c.fill=PatternFill("solid",fgColor="24476A")
        c.font=Font(bold=True,color="FFFFFF")
        ws.column_dimensions[c.column_letter].width=36 if "테이블" in str(c.value) or "오류" in str(c.value) else 25
    for i,row in enumerate(rows,2):
        ws.append(row)
        for j,v in enumerate(row,1):
            if isinstance(v,str): ws.cell(i,j).data_type="s"
    ws.freeze_panes="A2";ws.auto_filter.ref=ws.dimensions
    return ws

def display(records,key):
    r=records[key][0]
    return r["system"],r["table"]

def list_rows(records,keys,include_meta=False):
    result=[]
    for k in sorted(keys):
        rows=records[k];r=rows[0]
        row=[r["system"],r["table"],len(rows),r["row"]]
        if include_meta:
            row.extend([r["owner"],r["rowcounts"],r["space"],r["mega"]])
        result.append(row)
    return result

def make_report(merged,phase,errors,ms,ps,m_name,p_name,m_sheet,p_sheet):
    m,p=set(merged),set(phase)
    both=m&p; only_m=m-p; only_p=p-m
    duplicates={k for k,v in phase.items() if len(v)>1}
    w=Workbook();w.remove(w.active)
    summary=[
        ["취합 파일",m_name],["취합 시트",m_sheet],["Table List 파일",p_name],["Table List 시트",p_sheet],
        ["취합 Iteration 1 데이터 행",ms["Iteration 1 행"]],["목록 Iteration 1 데이터 행",ps["Iteration 1 행"]],
        ["취합 고유 테이블",len(m)],["목록 고유 테이블",len(p)],["양쪽 일치 테이블",len(both)],
        ["취합에만 존재(Table List 누락)",len(only_m)],["Table List에만 존재(취합 누락)",len(only_p)],
        ["Table List 중복 초과 행",sum(len(phase[k])-1 for k in duplicates)],["식별키 오류 행",len(errors)],
        ["정합성","일치" if m and p and not only_m and not only_p and not errors else "검토 필요"],
        ["판정 기준","Iteration 1 고유 시스템+테이블 집합 비교. 행수/RowCounts 일치는 검사하지 않음."],
        ["주의","취합 2번 시트에서 미확정 충돌로 빠진 테이블도 취합 누락으로 표시될 수 있음."],
    ]
    new_sheet(w,"01_정합성요약",["항목","값"],summary)
    systems=sorted({k[0] for k in m|p})
    stat=[]
    for sy in systems:
        a={k for k in m if k[0]==sy};b={k for k in p if k[0]==sy}
        display_sys=str((merged[next(iter(sorted(a)))][0] if a else phase[next(iter(sorted(b)))][0])["system"])
        stat.append([display_sys,len(a),len(b),len(a&b),len(a-b),len(b-a),"일치" if a==b else "검토 필요"])
    new_sheet(w,"02_시스템별정합성",["시스템","취합 테이블 수","목록 테이블 수","일치","취합에만 있음","목록에만 있음","결과"],stat)
    new_sheet(w,"03_TableList누락",["시스템","테이블","취합 컬럼 행수","취합 첫 행번호"],list_rows(merged,only_m))
    new_sheet(w,"04_취합누락",["시스템","테이블","목록 행수","목록 첫 행번호","시스템 담당자","RowCounts","TotalSpace_GB","Mega 과제 해당 여부"],list_rows(phase,only_p,True))
    new_sheet(w,"05_일치테이블",["시스템","테이블","취합 컬럼 행수","목록 행수"],[[*display(merged,k),len(merged[k]),len(phase[k])] for k in sorted(both)])
    new_sheet(w,"06_목록중복",["시스템","테이블","목록 행번호","시스템 담당자","RowCounts","TotalSpace_GB","Mega 과제 해당 여부"],[
        [r["system"],r["table"],r["row"],r["owner"],r["rowcounts"],r["space"],r["mega"]] for k in sorted(duplicates) for r in phase[k]])
    new_sheet(w,"07_식별키오류",["파일","시트","원본행","시스템","테이블","컬럼","오류"],errors)
    return w,len(m),len(p),len(both),len(only_m),len(only_p)

def main():
    parser=argparse.ArgumentParser(description="ITER1 취합 결과 vs Phase 1 Table List 정합성 검사")
    parser.add_argument("merged",type=Path)
    parser.add_argument("phase_list",type=Path)
    parser.add_argument("--output",type=Path,default=Path("ITER1_정합성.xlsx"))
    parser.add_argument("--merge-sheet",default="2",help="취합 결과 시트명/번호")
    parser.add_argument("--list-sheet",help="Table List 시트명/번호 (기본 자동 탐색)")
    parser.add_argument("--merge-header-row",type=int)
    parser.add_argument("--list-header-row",type=int)
    parser.add_argument("--case-sensitive",action="store_true")
    parser.add_argument("--erp-as-sap",action="store_true",help="ERP와 SAP 동일 시스템 취급(필요 시에만)")
    a=parser.parse_args()
    if any(v is not None and v<1 for v in (a.merge_header_row,a.list_header_row)):
        parser.error("헤더 행 번호는 1 이상")
    if a.output.exists() or a.output.suffix.lower()!=".xlsx" or a.output.resolve() in (a.merged.resolve(),a.phase_list.resolve()):
        parser.error("새 .xlsx 출력 파일명을 지정하세요.")
    m,me,ms,msh=read_book(a.merged,a.merge_sheet,True,a.merge_header_row,a.case_sensitive,a.erp_as_sap)
    p,pe,ps,psh=read_book(a.phase_list,a.list_sheet,False,a.list_header_row,a.case_sensitive,a.erp_as_sap)
    wb,nm,np,nb,nom,nop=make_report(m,p,me+pe,ms,ps,a.merged.name,a.phase_list.name,msh,psh)
    created=False
    try:
        with a.output.open("xb") as stream:
            created=True;wb.save(stream)
        with ZipFile(a.output) as z:
            if z.testzip() is not None: raise ValueError("Excel ZIP 검사 실패")
        check=load_workbook(a.output,read_only=True)
        try:
            if check.sheetnames!=wb.sheetnames: raise ValueError("Excel 시트 검사 실패")
        finally:
            check.close()
    except Exception:
        if created: a.output.unlink(missing_ok=True)
        raise
    finally:
        wb.close()
    print(f"취합 {nm} / 목록 {np} / 일치 {nb} / 취합에만 {nom} / 목록에만 {nop} / 키오류 {len(me)+len(pe)}")
    print(f"완료: {a.output}")

if __name__=="__main__":
    main()
