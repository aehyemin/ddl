# One command: reviewed merge -> exclude -> 7-column Flow 1 input.
# Optional --raw: merge a folder of original files first. Stops on unresolved rows.
import argparse, subprocess, sys, time
from pathlib import Path
from openpyxl import Workbook, load_workbook
HERE=Path(__file__).resolve().parent
HEADERS=["No","시스템","테이블","컬럼","Column 설명","데이터값","고유값 개수"]
def run(args):
    subprocess.run([sys.executable,*map(str,args)],check=True)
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

# Comparison aliases only: never modify displayed/source Schema values.
SYSTEM_GROUPS={
    "CAMS": ("CAMS",),
    "CRMS": ("CRMS",),
    "SFDC": ("SFDC","CRM"),
    "SAP": ("SAP","ERP","ERP(SAP)","SAP (ERP)"),
    "ESH": ("ESH","ESH (SHE Portal)","SHE Portal","SHE Portal (안전포탈)"),
    "LAS": ("LAS","LAS (법무)","LAS (법무시스템)"),
    # Shared LIMS is a separate system, not a synonym for either version.
    "LIMS": ("LIMS",),
    "LIMS_1.0": ("LIMS_1.0","LIMS1.0","LIMS 1.0"),
    "LIMS_2.0": ("LIMS_2.0","LIMS2.0","LIMS 2.0"),
    "MES": ("MES","MES(MES1.0 포함)"),
    "MX": ("MX","MX (eMBR 시스템)"),
    "SCP": ("SCP","SCP (SBL Client Portal)"),
}
SYSTEM_ALIASES={norm_header(a):canonical for canonical,aliases in SYSTEM_GROUPS.items() for a in aliases}

def system_display_key(value):
    s=str(value).strip()
    return SYSTEM_ALIASES.get(norm_header(s),re.sub(r"\s+","",s))

def configure_system_maps(pairs):
    for item in pairs or []:
        if "=" not in item: raise ValueError("--system-map 형식: 목록시스템=취합시스템")
        alias,canonical=(x.strip() for x in item.split("=",1))
        if not alias or not canonical: raise ValueError("--system-map 시스템명 공란")
        canonical=system_display_key(canonical)
        k=norm_header(alias)
        old=SYSTEM_ALIASES.get(k)
        if old is not None and old.casefold()!=canonical.casefold():
            raise ValueError("기존 시스템 매핑과 충돌: "+alias)
        SYSTEM_ALIASES[k]=canonical

def key(system,table,case_sensitive,erp_as_sap):
    if blank(system) or blank(table):
        raise ValueError("시스템/테이블 공란")
    table=str(table).strip()
    def s_norm(v):
        v=system_display_key(v)
        return v if case_sensitive else v.casefold()
    sy=s_norm(system)
    # Strip schema qualifier only if it agrees with the comparison system.
    # rsplit accommodates schema names such as LIMS_1.0.
    if "." in table:
        qualifier,table=(v.strip() for v in table.rsplit(".",1))
        if not qualifier or not table or s_norm(qualifier)!=sy:
            raise ValueError("시스템과 테이블 스키마 불일치")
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


def read_target_list(path,header,erp_as_sap):
    # Official sheet 3 is an allowlist: only Iteration 1 and 수집대상=대상.
    wb=load_workbook(path,data_only=True)
    try:
        if len(wb.worksheets)<3: raise ValueError("수집목록 3번 시트 없음")
        ws=wb.worksheets[2]
        mapping=None
        for h in [header] if header else range(1,min(10,ws.max_row)+1):
            if h>ws.max_row: continue
            heads=[norm_header(c.value) for c in ws[h]]
            groups=[{"시스템","시스템명","system","systemname"},TABLE_HEADERS,
                    {"iteration","iter","iteration구분","iterationno"},
                    {"수집대상","수집여부"}]
            hits=[[i for i,v in enumerate(heads,1) if v in g] for g in groups]
            if all(len(v)==1 for v in hits):
                mapping=(h,*[v[0] for v in hits]);break
        if mapping is None: raise ValueError(f"{ws.title}: 시스템/테이블명/Iteration/수집대상 헤더 누락 또는 중복")
        h,sc,tc,ic,fc=mapping
        merges=list(ws.merged_cells.ranges)
        grouped=defaultdict(list);errors=[];stats=Counter()
        for i,cells in enumerate(ws.iter_rows(min_row=h+1,max_row=ws.max_row,max_col=ws.max_column),h+1):
            if all(blank(c.value) for c in cells):continue
            system,table,iteration,status=(effective(ws,i,j,merges) for j in (sc,tc,ic,fc))
            it=re.sub(r"[\s_-]+","",str(iteration or "")).casefold()
            if it not in ("iteration1","iter1","1","1.0"):
                stats["Iteration 1 외 행"]+=1;continue
            stats["Iteration 1 행"]+=1
            status=str(status or "").strip()
            try: k=key(system,table,False,erp_as_sap)
            except ValueError as e:
                errors.append([system,table,i,status,str(e)]);continue
            grouped[k].append((system,table,i,status))
        targets={};decisions=[]
        for k,rows in grouped.items():
            statuses={v[3] for v in rows if v[3]}
            if "대상" in statuses and statuses-{"대상"}:
                decision="검토 필요"
            elif "대상" in statuses:
                decision="대상";targets[k]=rows
            else:
                decision="대상 아님"
            stats[decision]+=1
            decisions.append([rows[0][0],rows[0][1],", ".join(str(v[2]) for v in rows),
                              ", ".join(sorted(statuses)),decision,len(rows)])
        if not targets and not errors and not stats["검토 필요"]:
            raise ValueError("3번 시트에서 Iteration 1 + 수집대상=대상 테이블이 0개입니다. 목록을 확인하세요.")
        return targets,decisions,errors,stats,len(grouped),sum(len(v)-1 for v in grouped.values())
    finally: wb.close()

def build_exclusion_books(source_path, source_sheet, exclusion_path, header, erp_as_sap):
    print("수집목록 3번 시트 읽는 중 (Iteration 1, 대상)...",flush=True)
    targets, decisions, errors, stats, unique, duplicate=read_target_list(exclusion_path,header,erp_as_sap)
    print("취합 엑셀 읽는 중...",flush=True)
    source=load_workbook(source_path,data_only=True)
    try:
        selected=select_sheets(source,[source_sheet],False,1)
        ws,h,sc,tc=selected[0]
        merges=list(ws.merged_cells.ranges)
        present={}
        source_names=defaultdict(set)
        for i,cells in enumerate(ws.iter_rows(min_row=h+1,max_row=ws.max_row,max_col=ws.max_column),h+1):
            if all(blank(c.value) for c in cells):continue
            system,table=(effective(ws,i,j,merges) for j in (sc,tc))
            try: k=key(system,table,False,erp_as_sap)
            except ValueError: continue # filter_workbook records key errors
            present.setdefault(k,(system,table))
            source_names[k[0]].add(str(system).strip())
        # Build exclusions from the actual input complement, not from the old excluded-list tab.
        exclusions={k:[(system,table,"","목록 대상 아님")] for k,(system,table) in present.items() if k not in targets}
        filtered, audit, removed, tables=filter_workbook(source,exclusions,selected,False,erp_as_sap)
    finally:
        source.close()
    summary=audit["01_제외요약"]
    # Relabel synthetic exclusion totals so they cannot be mistaken for official excluded list counts.
    labels={"제외 목록 고유 테이블":"입력 중 ITER1 대상 목록에 없는 고유 테이블",
            "제외 목록 중복 행":"제거 비교키 중복 행",
            "현재 입력에 없는 제외 테이블":"입력 기반 제거 키 미일치"}
    for row in summary.iter_rows(min_row=2,max_col=1):
        if row[0].value in labels: row[0].value=labels[row[0].value]
    for label,val in [
        ("적용 방식","3번 시트의 Iteration 1 + 수집대상=대상만 유지"),
        ("관리 목록 Iteration 1 외 행",stats["Iteration 1 외 행"]),
        ("관리 목록 Iteration 1 행",stats["Iteration 1 행"]),
        ("관리 목록 Iteration 1 고유 테이블",unique),
        ("관리 목록 중복 초과 행",duplicate),
        ("수집 대상 고유 테이블",len(targets)),
        ("대상 목록과 취합 일치 테이블",len(set(present)&set(targets))),
        ("대상 목록에 있지만 취합본에 없는 테이블",len(set(targets)-set(present))),
        ("ITER1 대상 아님",stats["대상 아님"]),
        ("수집대상 충돌",stats["검토 필요"]),
        ("관리 목록 식별키 오류",len(errors)),
        ("판정","검토 필요" if errors or stats["검토 필요"] or not targets else "정상"),
    ]: append_safe(summary,[label,val])
    summary.auto_filter.ref=summary.dimensions
    exws=audit["03_제외목록결과"]
    exws.cell(1,3).value="목록 행번호(대상 없음)"
    exws.cell(1,6).value="제외 사유"
    for row in exws.iter_rows(min_row=2,max_col=6):
        row[5].value="ITER1 수집대상 목록에 없음"
    format_sheet(exws)
    write_records(audit,"06_관리목록판정",["시스템","테이블명","목록 행번호","수집대상 원본값","판정","목록 행수"],decisions)
    write_records(audit,"07_관리목록키오류",["시스템","테이블명","목록 행번호","수집대상","오류"],errors)
    write_records(audit,"08_대상목록대조",["시스템","테이블명","목록 행번호","취합 일치 여부"],
                  [[rows[0][0],rows[0][1],", ".join(str(v[2]) for v in rows),"Y" if k in present else "N"] for k,rows in targets.items()])
    target_names=defaultdict(set)
    for k,rows in targets.items():
        target_names[k[0]].update(str(r[0]).strip() for r in rows)
    keys=sorted(set(source_names)|set(target_names))
    write_records(audit,"09_시스템매핑",["비교키","취합본 시스템 원문","수집목록 시스템 원문","취합 고유테이블","목록 대상 테이블","일치 테이블","시스템 매핑 상태"],
        [[k,", ".join(sorted(source_names[k])),", ".join(sorted(target_names[k])),
          sum(sy==k for sy,t in present),sum(sy==k for sy,t in targets),
          sum(sy==k for sy,t in set(present)&set(targets)),
          "양쪽 존재" if source_names[k] and target_names[k] else "수집목록에 없음" if source_names[k] else "취합본에 시스템 없음"] for k in keys])
    audit._sheets.sort(key=lambda w:(not w.title[:2].isdigit(),w.title))
    print(f"대상 목록 {len(targets)}개 / 취합 일치 {len(set(present)&set(targets))}개 / 제거 테이블 {tables}개, 제거 행 {removed}개 / 대상 미일치 {len(set(targets)-set(present))}개 / 검토 {stats['검토 필요']}개",flush=True)
    return filtered,audit

def main():
    ap=argparse.ArgumentParser()
    ap.add_argument("source",type=Path,help="Reviewed merged workbook or raw folder with --raw")
    ap.add_argument("exclusion",type=Path,help="수집대상 목록: 3번 시트의 Iteration 1 + 대상만 유지")
    ap.add_argument("--raw",action="store_true")
    ap.add_argument("--output-dir",type=Path,default=Path("ITER1_prepared"))
    ap.add_argument("--reviewed",action="store_true",help="Confirm that all unresolved rows were reviewed and added to merge result if needed")
    ap.add_argument("--erp-as-sap",action="store_true",help="이전 명령 호환; ERP/SAP 기본 매핑")
    ap.add_argument("--system-map",action="append",help="확인된 추가 매핑. 예: 목록시스템=취합시스템")
    ap.add_argument("--exclude-header-row",type=int)
    a=ap.parse_args()
    configure_system_maps(a.system_map)
    started=time.monotonic()
    out=a.output_dir.resolve();out.mkdir(parents=True,exist_ok=True)
    src=a.source.resolve()
    if not a.exclusion.is_file(): raise ValueError("Exclusion workbook missing")
    if a.raw:
        if src.is_dir() and (a.exclusion.resolve().parent==src or out==src):
            raise ValueError("Keep raw folder separate from exclusion and outputs")
        merged=out/"01_ITER1_취합.xlsx"
        run([HERE/"2026-12-21_iter1_merge.py",src,"--output",merged])
        src=merged
    wb=load_workbook(src,read_only=True,data_only=True)
    try:
        # 정식 취합 시트 우선. 수동 정리본은 시트명이 달라도 필수 헤더로 식별.
        required={"Schema","Table","Column","Column 설명"}
        def valid(ws):
            headers=list(next(ws.values,()))
            return all(headers.count(h)==1 for h in required)
        if "02_취합결과" in wb.sheetnames:
            if not valid(wb["02_취합결과"]):
                raise ValueError("02_취합결과 필수 헤더 누락/중복")
            source_sheet="02_취합결과"
        else:
            candidates=[ws.title for ws in wb.worksheets if valid(ws)]
            if len(candidates)!=1:
                raise ValueError("취합 시트 자동 선택 실패: 필수 헤더가 있는 시트가 정확히 1개여야 합니다. 후보: "+repr(candidates))
            source_sheet=candidates[0]
        source_index=wb.sheetnames.index(source_sheet)+1
        print(f"취합 시트: {source_sheet} (시트 {source_index})")
        summary=dict((r[0],r[1]) for r in wb["01_취합요약"].values if len(r)>=2) if "01_취합요약" in wb.sheetnames else {}
        if (int(summary.get("작성값 미확정 후보",0)) or int(summary.get("식별키 오류 행",0))) and not a.reviewed:
            raise ValueError("Merge has unresolved/key errors. Review and complete 02_취합결과, then rerun without --raw and with --reviewed.")
        if a.reviewed and summary.get("고유 후보 수") is not None:
            merged_rows=sum(1 for row in list(wb[source_sheet].values)[1:] if any(v is not None and str(v).strip() for v in row))
            if merged_rows < int(summary["고유 후보 수"]):
                raise ValueError("Reviewed merge still has missing rows: add one resolved row per key to 02_취합결과")
    finally: wb.close()
    target=out/"02_ITER1_조회대상.xlsx"
    if target.exists(): raise FileExistsError("Use a new --output-dir")
    # 임시 XLSX를 만들지 않고 메모리에서 제외/감사 시트를 구성한다.
    wb,aw=build_exclusion_books(src,source_sheet,a.exclusion,a.exclude_header_row,a.erp_as_sap)
    dst=Workbook();ws=dst.active
    blocked=False
    try:
        decision_rows=list(aw["06_관리목록판정"].values)
        blocked=any(r[4] in ("검토 필요","미기입") for r in decision_rows[1:]) or aw["07_관리목록키오류"].max_row>1 or aw["04_키오류"].max_row>1
        def append_safe(sheet, values):
            values=list(values)
            sheet.append(values)
            row_index=sheet._current_row
            for j,value in enumerate(values,1):
                if isinstance(value,str): sheet.cell(row_index,j).data_type="s"
        def copy_sheet(source, title=None):
            dest=dst.create_sheet(title or source.title)
            for i,row in enumerate(source.values,1):
                append_safe(dest,row)
                if i%5000==0: print(f"시트 {dest.title}: {i}행 복사",flush=True)
            dest.freeze_panes="A2";dest.auto_filter.ref=dest.dimensions
        if blocked:
            ws.title="검토중단"
            ws.append(["수집대상 목록 또는 입력 키오류 검토 필요. Flow 1 실행 금지."])
        else:
            ws.title="조회대상";ws.append(HEADERS)
            rows=iter(wb[source_sheet].values);h=list(next(rows));ix=[h.index(k) for k in ("Schema","Table","Column","Column 설명")]
            seen=set()
            for i,row in enumerate(rows,1):
                if i%2000==0: print(f"조회대상 생성: {i}행",flush=True)
                values=[str(row[i]).strip() if row[i] is not None else "" for i in ix]
                key=tuple(v.casefold() for v in values[:3])
                if not all(key) or key in seen: raise ValueError("Blank/duplicate source key")
                seen.add(key)
                append_safe(ws,[len(seen),*values,"",""])
            if not seen:
                blocked=True;ws.title="검토중단";ws.delete_rows(1)
                ws.append(["수집 대상 컬럼 없음. Flow 1 실행 금지."])
            else:
                ws.freeze_panes="A2";ws.auto_filter.ref=ws.dimensions
        copy_sheet(wb[source_sheet], "02_취합결과")
        for sh in aw.worksheets: copy_sheet(sh)
        print("최종 엑셀 저장 중...",flush=True)
        made=False
        try:
            with target.open("xb") as fp:
                made=True;dst.save(fp)
            check=load_workbook(target,read_only=True)
            try:
                if check.sheetnames!=dst.sheetnames: raise ValueError("Output sheet verification failed")
            finally: check.close()
        except Exception:
            if made: target.unlink(missing_ok=True)
            raise
    finally: aw.close();wb.close();dst.close()
    if blocked: raise ValueError(f"Exclusion list needs review: {target}. Fix and use a new output directory.")
    print(f"Ready: {target} / {len(seen)} columns / {time.monotonic()-started:.1f}s",flush=True)
if __name__=="__main__": main()
