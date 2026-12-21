# Filter selected Excel data sheets by exact normalized (system/schema, table) pairs.
# python 2026-12-21_exclude_tables.py "후보.xlsx" "수집제외목록.xlsx" --output "최종.xlsx"
# 관리 목록 3번 시트: 시스템/테이블명/수집 여부(대상, 제외). No DB/LLM.
import argparse
import time
import re
from collections import Counter, defaultdict
from pathlib import Path
from zipfile import ZipFile
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

SYSTEM_HEADERS={"시스템","시스템명","schema","schemaname","system","systemname"}
TABLE_HEADERS={"테이블","테이블명","table","tablename"}

def norm_header(x):
    return re.sub(r"\s+","",str(x or "")).casefold()

def blank(x):
    return x is None or isinstance(x,str) and not x.strip()

def header_info(ws, forced=None):
    for i in [forced] if forced else range(1,min(10,ws.max_row)+1):
        if i>ws.max_row:
            continue
        h=[norm_header(c.value) for c in ws[i]]
        sc=[j for j,v in enumerate(h,1) if v in SYSTEM_HEADERS]
        tc=[j for j,v in enumerate(h,1) if v in TABLE_HEADERS]
        if len(sc)==len(tc)==1:
            return i,sc[0],tc[0]
    return None

def select_sheets(wb,specs,all_sheets=False,header=None):
    if specs:
        selected=[]
        for spec in specs:
            if spec in wb.sheetnames:
                ws=wb[spec]
            elif spec.isdecimal() and 1<=int(spec)<=len(wb.worksheets):
                ws=wb.worksheets[int(spec)-1]
            else:
                raise ValueError(f"시트 없음: {spec}")
            if ws in selected:
                raise ValueError(f"중복 시트 지정: {spec}")
            selected.append(ws)
    else:
        selected=[ws for ws in wb.worksheets if header_info(ws,header)]
        if len(selected)!=1 and not all_sheets:
            raise ValueError("대상 시트를 자동으로 하나 선택할 수 없습니다. --sheet 또는 --all-sheets 사용: "+", ".join(ws.title for ws in selected))
    if not selected:
        raise ValueError("시스템/테이블 헤더가 있는 대상 시트 없음")
    result=[]
    for ws in selected:
        h=header_info(ws,header)
        if h is None:
            raise ValueError(f"{ws.title}: 시스템/테이블 헤더 없음 또는 중복")
        result.append((ws,*h))
    return result

def effective(ws,r,c,merges):
    v=ws.cell(r,c).value
    if v is not None:
        return v
    for area in merges:
        if area.min_row<=r<=area.max_row and area.min_col<=c<=area.max_col:
            return ws.cell(area.min_row,area.min_col).value
    return None

def key(system,table,case_sensitive,erp_as_sap):
    if blank(system) or blank(table):
        raise ValueError("시스템/테이블 공란")
    system=str(system).strip()
    table=str(table).strip()
    def s_norm(v):
        if erp_as_sap and v.casefold()=="erp":
            v="SAP"
        return v if case_sensitive else v.casefold()
    sy=s_norm(system)
    # Only strip an explicit schema qualifier if it agrees with the system.
    parts=table.split(".")
    if len(parts)==2:
        if s_norm(parts[0].strip())!=sy or not parts[1].strip():
            raise ValueError("시스템과 테이블 스키마 불일치")
        table=parts[1].strip()
    elif len(parts)!=1:
        raise ValueError("테이블명 형식 확인 필요")
    return sy,table if case_sensitive else table.casefold()

def read_list(path,spec,header,case_sensitive,erp_as_sap):
    # 관리 목록은 Schema가 아니라 시스템 헤더를 기준으로 하며, 수집 여부를 읽는다.
    wb=load_workbook(path,data_only=True)
    try:
        spec=spec or "3"
        if spec in wb.sheetnames:
            ws=wb[spec]
        elif spec.isdecimal() and 1<=int(spec)<=len(wb.worksheets):
            ws=wb.worksheets[int(spec)-1]
        else:
            raise ValueError(f"대상/제외 목록 시트 없음: {spec}")
        mapping=None
        for h in [header] if header else range(1,min(10,ws.max_row)+1):
            if h>ws.max_row: continue
            heads=[norm_header(c.value) for c in ws[h]]
            sc=[i for i,v in enumerate(heads,1) if v in {"시스템","시스템명","system","systemname"}]
            tc=[i for i,v in enumerate(heads,1) if v in TABLE_HEADERS]
            fc=[i for i,v in enumerate(heads,1) if v in {"수집여부"}]
            if len(sc)==len(tc)==len(fc)==1:
                mapping=(h,sc[0],tc[0],fc[0]);break
        if mapping is None:
            raise ValueError(f"{ws.title}: 시스템/테이블명/수집 여부 헤더 누락 또는 중복")
        h,sc,tc,fc=mapping
        merges=list(ws.merged_cells.ranges)
        source=defaultdict(list)
        errors=[]
        last_row,last_col=ws.max_row,ws.max_column
        for i,cells in enumerate(ws.iter_rows(min_row=h+1,max_row=last_row,max_col=last_col),h+1):
            if all(blank(c.value) for c in cells):
                continue
            system,table,status=(effective(ws,i,j,merges) for j in (sc,tc,fc))
            status=str(status or "").strip()
            try:
                k=key(system,table,case_sensitive,erp_as_sap)
            except ValueError as e:
                errors.append([system,table,i,status,str(e)])
                continue
            source[k].append((system,table,i,status))
        if not source:
            raise ValueError("대상/제외 목록에 유효한 테이블이 없습니다.")
        exclusions={}
        decisions=[]
        stats=Counter()
        for k,rows in source.items():
            statuses={v[3] for v in rows if v[3]}
            unknown=statuses-{"대상","제외"}
            if unknown or {"대상","제외"}.issubset(statuses):
                decision="검토 필요"
            elif statuses=={"제외"}:
                decision="제외"
                exclusions[k]=rows
            elif statuses=={"대상"}:
                decision="대상"
            else:
                decision="미기입"
            stats[decision]+=1
            decisions.append([rows[0][0],rows[0][1],", ".join(str(v[2]) for v in rows),
                              ", ".join(sorted(statuses)),decision,len(rows)])
        return exclusions,decisions,errors,stats,len(source),sum(len(v)-1 for v in source.values())
    finally:
        wb.close()

def append_safe(ws,values,formats=None):
    ws.append(values)
    i=ws._current_row
    for j,v in enumerate(values,1):
        if isinstance(v,str):
            ws.cell(i,j).data_type="s"
        if formats and formats[j-1]:
            ws.cell(i,j).number_format=formats[j-1]

def format_sheet(ws):
    for c in ws[1]:
        c.fill=PatternFill("solid",fgColor="24476A")
        c.font=Font(bold=True,color="FFFFFF")
        ws.column_dimensions[c.column_letter].width=24
    ws.freeze_panes="A2"
    ws.auto_filter.ref=ws.dimensions

def new_book():
    w=Workbook();w.remove(w.active);return w

def write_records(wb,title,headers,rows):
    ws=wb.create_sheet(title)
    append_safe(ws,headers)
    for row in rows:
        append_safe(ws,row)
    format_sheet(ws)

def filter_workbook(wb,exclusions,selected,case_sensitive,erp_as_sap):
    out,audit=new_book(),new_book()
    counts=[]; hits=Counter(); system_counts=defaultdict(lambda: [set(),set(),set(),0,0,0])
    removed_pairs=Counter(); invalid=[]
    for idx,(src,h,sc,tc) in enumerate(selected,1):
        ws=out.create_sheet(src.title)
        ex= audit.create_sheet(f"제외행_{idx}")
        headers=[c.value for c in src[h]]
        append_safe(ws,headers)
        append_safe(ex,["원본시트","원본행",*headers])
        merges=list(src.merged_cells.ranges)
        before=removed=kept=bad=0
        tables_before=set(); tables_after=set(); tables_removed=set()
        last_row,last_col=src.max_row,src.max_column
        for i,cells in enumerate(src.iter_rows(min_row=h+1,max_row=last_row,max_col=last_col),h+1):
            if (i-h)%2000==0 or i==last_row:
                print(f"수집제외 비교: {i-h}/{last_row-h}행",flush=True)
            if all(blank(c.value) for c in cells):
                continue
            values=[c.value for c in cells]; formats=[c.number_format for c in cells]
            # Preserve effective key values from true merged cells, never fill ordinary blanks.
            values[sc-1]=effective(src,i,sc,merges)
            values[tc-1]=effective(src,i,tc,merges)
            before+=1
            try:
                k=key(values[sc-1],values[tc-1],case_sensitive,erp_as_sap)
            except ValueError as e:
                bad+=1; kept+=1
                invalid.append([src.title,i,values[sc-1],values[tc-1],str(e)])
                append_safe(ws,values,formats)
                continue
            tables_before.add(k); sys=system_counts[k[0]];sys[0].add(k[1]);sys[3]+=1
            if k in exclusions:
                removed+=1; hits[k]+=1; tables_removed.add(k);sys[1].add(k[1]);sys[4]+=1
                removed_pairs[(src.title,*k)]+=1
                append_safe(ex,[src.title,i,*values],["","",*formats])
            else:
                kept+=1; tables_after.add(k);sys[2].add(k[1]);sys[5]+=1
                append_safe(ws,values,formats)
        format_sheet(ws);format_sheet(ex)
        counts.append([src.title,before,removed,kept,bad,len(tables_before),len(tables_removed),len(tables_after)])
    summary=audit.create_sheet("01_제외요약",0)
    append_safe(summary,["항목","값"])
    for label,value in [
        ("제외 목록 고유 테이블",len(exclusions)),
        ("제외 목록 중복 행",sum(len(v)-1 for v in exclusions.values())),
        ("일치한 제외 테이블",len(hits)),
        ("현재 입력에 없는 제외 테이블",len(exclusions)-len(hits)),
        ("전체 원본 행",sum(r[1] for r in counts)),
        ("제외 행",sum(r[2] for r in counts)),
        ("유지 행",sum(r[3] for r in counts)),
        ("키 오류(유지, 확인 필요)",len(invalid)),
    ]: append_safe(summary,[label,value])
    format_sheet(summary)
    write_records(audit,"02_시트별통계",["시트","원본행","제외행","유지행","키오류(유지)","원본 고유테이블","제외 고유테이블","유지 고유테이블"],counts)
    write_records(audit,"03_제외목록결과",["시스템","테이블","목록 행번호","제외된 행수","처리"],[[v[0][0],v[0][1],", ".join(str(x[2]) for x in v),hits[k],"제외" if hits[k] else "입력에 없음"] for k,v in exclusions.items()])
    write_records(audit,"04_키오류",["시트","엑셀행","시스템","테이블","오류"],invalid)
    write_records(audit,"05_시스템별통계",["시스템(비교키)","원본 고유테이블","제외 고유테이블","유지 고유테이블","원본 유효키 행","제외 행","유지 유효키 행"],[[k,len(v[0]),len(v[1]),len(v[2]),*v[3:]] for k,v in sorted(system_counts.items())])
    # Move audit summaries before excluded row sheets.
    audit._sheets.sort(key=lambda w: (not w.title[:2].isdigit(),w.title))
    return out,audit,sum(r[2] for r in counts),len(hits)

def save_verified(wb,path,created):
    with path.open("xb") as f:
        created.append(path)
        wb.save(f)
    with ZipFile(path) as z:
        if z.testzip() is not None:
            raise ValueError(f"Excel ZIP 검증 실패: {path}")
    check=load_workbook(path,read_only=True)
    try:
        if check.sheetnames!=wb.sheetnames:
            raise ValueError(f"Excel 시트 검증 실패: {path}")
    finally:
        check.close()

def main():
    ap=argparse.ArgumentParser(description="수집 제외 목록의 시스템+테이블에 해당하는 행 제거")
    ap.add_argument("source",type=Path,help="취합/공통코드 후보 엑셀")
    ap.add_argument("exclusion",type=Path,help="제외 목록 엑셀")
    ap.add_argument("--output",type=Path,default=Path("수집제외_적용.xlsx"))
    ap.add_argument("--audit",type=Path,help="별도 제외내역 파일명")
    ap.add_argument("--sheet",action="append",help="대상 시트명 또는 1부터 시작하는 번호. 여러 번 지정 가능")
    ap.add_argument("--all-sheets",action="store_true",help="시스템/테이블 헤더가 있는 모든 시트. 기존 요약 시트 제외")
    ap.add_argument("--exclude-sheet",default="3",help="대상/제외 목록 시트명/번호(기본 3)")
    ap.add_argument("--header-row",type=int,help="대상 헤더 행번호")
    ap.add_argument("--exclude-header-row",type=int,help="제외 목록 헤더 행번호")
    ap.add_argument("--case-sensitive",action="store_true")
    ap.add_argument("--erp-as-sap",action="store_true",help="ERP와 SAP를 같은 시스템으로 비교(필요한 경우만)")
    args=ap.parse_args()
    started=time.monotonic()
    if args.sheet and args.all_sheets:
        ap.error("--sheet와 --all-sheets는 동시에 지정하지 마세요.")
    if any(v is not None and v<1 for v in (args.header_row,args.exclude_header_row)):
        ap.error("헤더 행 번호는 1 이상")
    audit=args.audit or args.output.with_name(args.output.stem+"_제외내역.xlsx")
    paths=[args.source,args.exclusion,args.output,audit]
    if len({p.resolve() for p in paths})!=4:
        ap.error("입력과 출력 경로는 모두 달라야 합니다.")
    for p in (args.output,audit):
        if p.suffix.lower()!=".xlsx" or p.exists():
            ap.error(f"새 .xlsx 출력 파일명을 지정하세요: {p}")
    print('수집목록 읽는 중...',flush=True)
    exclusions, decisions, list_errors, list_stats, list_unique, list_duplicates=read_list(args.exclusion,args.exclude_sheet,args.exclude_header_row,args.case_sensitive,args.erp_as_sap)
    print('취합 엑셀 읽는 중...',flush=True)
    source=load_workbook(args.source,data_only=True)
    try:
        selected=select_sheets(source,args.sheet,args.all_sheets,args.header_row)
        out,log,n,t=filter_workbook(source,exclusions,selected,args.case_sensitive,args.erp_as_sap)
        summary=log["01_제외요약"]
        for label,value in [
            ("관리 목록 고유 테이블",list_unique),
            ("관리 목록 중복 초과 행",list_duplicates),
            ("수집 대상 테이블",list_stats["대상"]),
            ("수집 제외 테이블",list_stats["제외"]),
            ("수집 여부 충돌/비정상(유지)",list_stats["검토 필요"]),
            ("수집 여부 미기입(유지)",list_stats["미기입"]),
            ("관리 목록 식별키 오류",len(list_errors)),
            ("판정","검토 필요" if list_errors or list_stats["검토 필요"] or list_stats["미기입"] else "정상"),
        ]: append_safe(summary,[label,value])
        summary.auto_filter.ref=summary.dimensions
        write_records(log,"06_관리목록판정",["시스템","테이블명","목록 행번호","수집 여부 원본값","판정","목록 행수"],decisions)
        write_records(log,"07_관리목록키오류",["시스템","테이블명","목록 행번호","수집 여부","오류"],list_errors)
        log._sheets.sort(key=lambda w:(not w.title[:2].isdigit(),w.title))
        print('제외 결과 저장 중...',flush=True)
        created=[]
        try:
            save_verified(out,args.output,created)
            save_verified(log,audit,created)
        except Exception:
            for p in created:p.unlink(missing_ok=True)
            raise
        finally:
            out.close();log.close()
    finally:
        source.close()
    print(f"완료: 제외 테이블 {t}개, 제외 행 {n}개 / {args.output} / {audit}")
    print(f"관리 목록: 대상 {list_stats['대상']} / 제외 {list_stats['제외']} / 검토 {list_stats['검토 필요']} / 미기입 {list_stats['미기입']} / 키오류 {len(list_errors)} / {time.monotonic()-started:.1f}s",flush=True)

if __name__=="__main__":
    main()
