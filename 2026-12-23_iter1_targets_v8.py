"""두 문서의 지정 Iteration 합집합에서 원천 정의서의 명시적 제외를 차감한다.
python 2026-12-23_iter1_targets_v8.py "master.xlsx" "source.xlsx" --output "01_ITER1_수집대상테이블.xlsx"
--columns "Source폴더" 지정 시 원본 2번 시트 전체 차수에서 LIMS 컬럼을 비교한다.
원천 정의서와 고객 Schema의 LIMS는 LIMS1, 마스터 통합명 LIMS는 통합 범위다.
원본 엑셀은 수정하지 않는다. 필요 패키지: openpyxl
"""
import argparse
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter, column_index_from_string


def clean(value):
    return "" if value is None else str(value).replace("\u200b", "").replace("\ufeff", "").strip()


def norm(value):
    return re.sub(r"\s+", "", clean(value)).upper()


ALIASES = {
    "CRM":"SFDC", "ERP":"SAP", "ERP(SAP)":"SAP", "SAP(ERP)":"SAP",
    "LAS(법무시스템)":"LAS", "LAS(법무)":"LAS", "SCP(SBLCLIENTPORTAL)":"SCP",
    "SHEPORTAL(안전포탈)":"ESH", "SHEPORTAL":"ESH", "ESH(SHEPORTAL)":"ESH",
    "LIMS(LIMS1.0,LIMS2.0)":"LIMS", "LIMS1.0":"LIMS1", "LIMS2.0":"LIMS2",
    "LIMS_1.0":"LIMS1", "LIMS_2.0":"LIMS2"
}
SYSTEMS = set("EAM EQUIS SAP LIMS LIMS1 LIMS2 MDM BCMS BSCM CAMS CRMS LAS SCP SFDC ESH SRM".split())


def system(value):
    return ALIASES.get(norm(value), norm(value))


def parse_key(s, t):
    sys, table = system(s), clean(t)
    if not sys or not table:
        raise ValueError("시스템 또는 테이블명 공란")
    if "." in table:
        prefix, table = map(str.strip, table.rsplit(".", 1))
        if system(prefix) != sys or not table:
            raise ValueError("시스템과 테이블 접두어 불일치")
    return (sys, table.casefold()), table


def find_exclusion(ws, header, keys, override, iteration):
    # 같은 이름의 다른 파일, 숨김 시트, 다단 헤더를 대조할 수 있도록 실제 좌표를 출력한다.
    indices = []
    last = ""
    it = keys[2]
    spans = {rg.min_row:rg.max_row for rg in ws.merged_cells.ranges
             if rg.min_col == rg.max_col == it}
    end = 0
    for i in range(header+1,ws.max_row+1):
        if i > end:
            last = re.sub(r"[-_]", "", norm(ws.cell(i,it).value))
            end = spans.get(i,i)
        if last in {f"ITERATION{iteration}", f"ITER{iteration}", str(iteration), f"{iteration}.0"}:
            indices.append(i)
    top = max(1,header-5)
    bottom = min(ws.max_row,header+5)
    for i in range(header+1,bottom+1):
        if re.fullmatch(r"(?:ITERATION|ITER)?[-_]?\d+(?:\.0)?",norm(ws.cell(i,it).value)):
            bottom=i-1
            break
    candidates=set()
    selected=column_index_from_string(override.strip().upper()) if override else None
    print(f"[열 진단] Iteration {iteration} / 기본 헤더 {header}행")
    for col in range(1,ws.max_column+1):
        letter=get_column_letter(col)
        parts=[(i,clean(ws.cell(i,col).value)) for i in range(top,bottom+1)]
        tokens=[re.sub("[^가-힣A-Z0-9]","",v.upper()) for _,v in parts]
        eligible=any(re.fullmatch(r"수집대상제외(?:여부)?(?:(?:및|또는)?추가(?:여부)?)?",v)
                     for v in tokens+[a+b for a,b in zip(tokens,tokens[1:])])
        if eligible and col not in keys:
            candidates.add(col)
        counts=Counter(norm(ws.cell(i,col).value) for i in indices)
        if col not in keys+[9,selected] and not eligible and not counts["제외"] and not any("제외" in t for t in tokens):
            continue
        titles=" / ".join(f"{letter}{i}={v[:50]!r}" for i,v in parts if v)
        counts_other=sum(v for k,v in counts.items() if k not in ("","제외","추가","대상","-"))
        print(f"  {letter}열 {titles or '(헤더 없음)'}")
        if col not in keys:
            print(f"    제외 {counts['제외']} / 공란 {counts['']} / 추가 {counts['추가']} / 대상 {counts['대상']} / 기타 {counts_other}")
    if not selected and len(candidates)==1:
        selected=next(iter(candidates))
    if not selected or selected in keys or selected>ws.max_column:
        raise ValueError("제외 열을 확정할 수 없습니다. 위 진단에서 확인한 열 문자를 --exclude-col K 형식으로 지정하세요.")
    print("선택한 제외 기준 열:",get_column_letter(selected))
    return selected


def read_sheet(path, master, iteration, problems, override=None):
    book = load_workbook(path, data_only=True)
    grouped = defaultdict(list)
    index = 3
    label = "마스터" if master else "정의서"
    fields = (["SystemName", "TableName", "Iteration", "수집대상 제외 및 추가여부"]
              if master else ["시스템", "테이블명", "Iteration", "수집여부"])
    try:
        expected = "수집대상테이블마스터" if master else "3.정형_테이블목록"
        matches=[w for w in book.worksheets if norm(w.title)==norm(expected)]
        if not matches and len(book.worksheets)<index:
            raise ValueError(f"{path.name}에서 {expected} 시트를 찾지 못했습니다")
        ws = matches[0] if len(matches)==1 else book.worksheets[index-1]
        index=book.worksheets.index(ws)+1
        print(f"[{label}] {path.resolve()} / {index}번 시트 {ws.title}",flush=True)
        required = list(map(norm, fields[:3] if master else fields))
        rows = [[norm(x).lstrip("-–·") for x in row]
                for row in ws.iter_rows(max_row=min(80,ws.max_row), values_only=True)]
        if not master:
            aliases={"시스템명":"시스템","SYSTEMNAME":"시스템","TABLENAME":"테이블명",
                     "ITER":"ITERATION","ITERATION구분":"ITERATION","ITERATIONNO":"ITERATION",
                     "수집대상":"수집여부"}
            rows=[[aliases.get(v,v) for v in row] for row in rows]
        # 세로 병합된 헤더는 아래쪽 행에서도 검색한다.
        for rg in ws.merged_cells.ranges:
            if rg.min_col == rg.max_col and rg.min_row <= len(rows):
                j = rg.min_col-1
                if rows[rg.min_row-1][j] in required:
                    for i in range(rg.min_row, min(rg.max_row,len(rows))):
                        rows[i][j] = rows[rg.min_row-1][j]
        best = []
        for n, row in enumerate(rows, 1):
            names = row.copy()
            if sum(f in names for f in required) > sum(f in best for f in required):
                best, best_n = names, n
            if all(f in names for f in required):
                duplicates = [v for v,f in zip(fields,required) if names.count(f)>1]
                if duplicates:
                    raise ValueError(f"{ws.title} {n}행 필수 헤더 중복: {duplicates}")
                cols = [names.index(f)+1 for f in required]
                if master:
                    cols.append(find_exclusion(ws,n,cols,override,iteration))
                break
        else:
            missing = [v for v,f in zip(fields,required) if f not in best]
            hint = f"{best_n}행 기준 " if best else ""
            raise ValueError(f"{ws.title} {hint}찾지 못한 필수 헤더: {missing}")
        print(f"{label} {path.name} / {index}번 시트 {ws.title} / 헤더 {n}행",flush=True)
        merged = {}
        for rg in ws.merged_cells.ranges:
            if rg.min_col == rg.max_col and rg.min_col in cols and rg.min_row > n:
                v = ws.cell(rg.min_row,rg.min_col).value
                for i in range(rg.min_row+1,rg.max_row+1):
                    merged[i,rg.min_col] = v
        for i in range(n+1,ws.max_row+1):
            vals = [clean(merged.get((i,c),ws.cell(i,c).value)) for c in cols]
            if not any(vals) or (master and not any(vals[:3]) and norm(vals[3]) not in ("제외","추가","대상")):
                continue
            if list(map(norm, vals[:3]))==required[:3]:
                continue
            s,t,status = vals[0],vals[1],vals[-1]
            def issue(msg):
                problems.append([s,t,"확인",msg,str(i) if master else "",str(i) if not master else "",
                                 status if master else "",status if not master else ""])
            marker = re.sub(r"[-_]", "", norm(vals[2]))
            hit = marker in {f"ITERATION{iteration}",f"ITER{iteration}",str(iteration),f"{iteration}.0"}
            if not hit:
                if (s or t) and not re.fullmatch(r"(?:ITERATION|ITER)?\d+(?:\.0)?",marker):
                    issue("Iteration 공란 또는 형식 확인: "+vals[2])
                if master:
                    continue
            try:
                key, table = parse_key(s,t)
            except ValueError as exc:
                issue(str(exc))
                continue
            grouped[key].append((i,s,table,status,hit,vals[2]))
        print(f"{label} 유효 행 {sum(map(len,grouped.values())):,} / 고유 테이블 {len(grouped):,}")
        return grouped
    finally:
        book.close()


def describe(rows, status=False):
    if status:
        return " / ".join(dict.fromkeys(s+"="+(v or "(공란)") for i,s,t,v,*_ in rows))
    return ", ".join(str(i) for i,s,t,v,*_ in rows)


def lims_version(value):
    s=system(value)
    return "LIMS1" if s=="LIMS" else s


def reconcile(master, source, problems):
    included, excluded, missing, comparison = [], [], [], []
    stats = defaultdict(Counter)
    lims_audit=[]
    def normalize_groups(groups):
        out = defaultdict(list)
        for (sys,t),rows in groups.items():
            if sys in {"LIMS1","LIMS2"}:
                sys="LIMS"
            out[sys,t].extend(rows)
        return out
    master,source=map(normalize_groups,(master,source))
    keys = set(master) | {k for k,rs in source.items() if any(r[4] for r in rs)}
    for sys,t in sorted(keys):
        m = master.get((sys,t),[])
        all_src = list(source.get((sys,t),[]))

        src=[r for r in all_src if r[4]]
        other=[r for r in all_src if not r[4] and norm(r[3])=="제외"]
        relevant=src+other
        table=(m or src)[0][2]
        origin="양쪽" if m and src else ("모델링팀만" if m else "파이프라인팀만")
        a={norm(r[3]) for r in m}
        b={norm(r[3]) for r in relevant}
        notes=[]
        versions={}
        if sys=="LIMS":
            # Within each version a pipeline exclusion wins, never across versions.
            master_versions={system(r[1]) for r in m}
            for ver in ("LIMS1","LIMS2"):
                per=[r for r in relevant if lims_version(r[1])==ver]
                flags={norm(r[3]) for r in per}
                present=any(r[4] for r in per) or ver in master_versions
                if "제외" in flags:
                    versions[ver]="제외"
                    if "대상" in flags:
                        notes.append(ver+" 정의서 내 판정 충돌")
                elif present or ("LIMS" in master_versions and not src):
                    versions[ver]="대상"
                else:
                    versions[ver]="해당 차수 없음"
            available=[v for v in ("LIMS2","LIMS1") if versions[v]=="대상"]
            selected=available[0] if available else "LIMS"
            lims_audit.append([table,versions["LIMS1"],versions["LIMS2"],selected if available else "제외",
                               describe(relevant),describe(relevant,True)])
            if versions["LIMS1"]!=versions["LIMS2"] and "제외" in versions.values() and available:
                print(f"[버전별 판정] {table} / {versions} / {selected} 채택 / 정의서 {describe(relevant)}행")
        if sys not in SYSTEMS:
            notes.append("시스템명 확인")
        if len(m)>1:
            notes.append("마스터 중복")
        if len({system(r[1]) for r in src})<len(src):
            notes.append("정의서 중복")
        if "제외" in a and a-{"제외"}:
            notes.append("마스터 내 판정 충돌")
        if sys!="LIMS" and {"대상","제외"}<=b:
            notes.append("정의서 내 판정 충돌")
        if other:
            notes.append("지정 Iteration 외 정의서 제외 적용: "+", ".join(
                f"{r[0]}행({r[5] or '공란'})" for r in other))
        if b-{"대상","제외"}:
            notes.append("정의서 수집여부 공란 또는 기타")
        if a-{"","추가","대상","제외","-"}:
            notes.append("마스터 상태 확인")
        ma = "대상 / 제외" if "마스터 내 판정 충돌" in notes else ("제외" if "제외" in a else "대상")
        if not m:
            ma="해당 차수 없음"
        sb=" / ".join(x for x in ("대상","제외") if x in b)
        if b-{"대상","제외"}:
            sb=(sb+" / " if sb else "")+"확인 필요"
        sb=sb or ("다른 차수만" if all_src else "미등록")
        if sys=="LIMS":
            result="대상" if available else "제외"
            sb=" / ".join(v+" "+versions[v] for v in ("LIMS1","LIMS2"))
            compared=result if relevant else "미등록"
            sys=selected
        else:
            result="제외" if "제외" in b else "대상"
            compared=sb
        if m and (("제외" in a and "대상" in compared) or (a-{"제외"} and "제외" in compared)):
            match="불일치"
            notes.append("문서 간 판정 불일치")
        elif ma==compared and ma in ("대상","제외"):
            match="일치"
        else:
            match="확인 필요"
        why=[sb] if versions else []
        if result=="제외":
            why.append("원천 정의서 제외")
        elif "제외" in a:
            why.append("마스터 제외만 있어 수집 유지")
        if origin!="양쪽":
            why.append(origin+" 해당 차수")
        row=[sys,table,result," / ".join(why+notes),describe(m),describe(relevant),
             describe(m,True),describe(relevant,True)]
        comparison.append([sys,table,ma,sb,match,result,*row[4:6],row[3],origin,
                           ", ".join(f"{r[0]}행={r[5] or '공란'}" for r in all_src)])
        (excluded if result=="제외" else included).append(row)
        stats[sys][result]+=1
        stats[sys][origin]+=1
        if origin!="양쪽":
            missing.append(row)
        if notes:
            problems.append(row)
            stats[sys]["확인"]+=1
    return included,excluded,missing,stats,comparison,lims_audit


def compare_columns(path, audit, args):
    """Source의 원본 Iteration 필터 없이 테이블, 컬럼별로 버전 우선순위 적용."""
    paths=sorted(path.iterdir()) if path.is_dir() else [path]
    paths=[p for p in paths if p.suffix.lower() in (".xlsx",".xlsm") and p.is_file()
           and not p.name.startswith("~$") and p.resolve() not in {args.master.resolve(),args.source.resolve()}]
    if not paths:
        raise ValueError("--columns에 고객 Source xlsx 또는 원본 전용 폴더를 지정하세요.")
    target={r[0].casefold():r for r in audit}
    found=defaultdict(lambda:defaultdict(list))
    issues=[]
    aliases=[{"SCHEMA","SCHEMANAME","스키마","시스템"},{"TABLE","TABLENAME","테이블","테이블명"},
             {"COLUMN","COLUMNNAME","컬럼","컬럼명"},{"COLUMN설명","컬럼설명","속성명(한글)"}]
    for p in paths:
        print("[Source]",p.name,flush=True)
        wb=load_workbook(p,data_only=True)
        try:
            if len(wb.worksheets)<2:
                raise ValueError(f"{p.name} 두 번째 시트 없음")
            ws=wb.worksheets[1]
            for h,row in enumerate(ws.iter_rows(max_row=min(ws.max_row,80),values_only=True),1):
                hits=[[j for j,v in enumerate(row,1) if norm(v) in names] for names in aliases]
                if all(len(x)==1 for x in hits[:3]):
                    break
            else:
                raise ValueError(f"{p.name} 2번 시트 Schema/Table/Column 헤더 확인 필요")
            if len(hits[3])>1:
                raise ValueError(f"{p.name} Column 설명 헤더 중복")
            cols=[x[0] for x in hits if x]
            merged={}
            for rg in ws.merged_cells.ranges:
                if rg.min_col==rg.max_col and rg.min_col in cols[:2] and rg.min_row>h:
                    val=ws.cell(rg.min_row,rg.min_col).value
                    for i in range(rg.min_row+1,rg.max_row+1):
                        merged[i,rg.min_col]=val
            for i in range(h+1,ws.max_row+1):
                schema=clean(merged.get((i,cols[0]),ws.cell(i,cols[0]).value))
                v=lims_version(schema)
                if v not in ("LIMS1","LIMS2"):
                    continue
                table=clean(merged.get((i,cols[1]),ws.cell(i,cols[1]).value))
                column=clean(ws.cell(i,cols[2]).value)
                desc=clean(ws.cell(i,cols[3]).value) if len(cols)>3 else ""
                if "." in table:
                    prefix,table=map(str.strip,table.rsplit(".",1))
                    if lims_version(prefix)!=v:
                        issues.append([v,table,column,"스키마 불일치",f"{p.name} {i}행"])
                        continue
                if not table or not column:
                    issues.append([v,table,column,"식별키 공란",f"{p.name} {i}행"])
                    continue
                if table.casefold() in target:
                    found[table.casefold(),column.casefold()][v].append((column,desc,f"{p.name} {i}행"))
        finally:
            wb.close()
    chosen,detail=[],[]
    seen=set()
    for (key,col),versions in sorted(found.items()):
        table,s1,s2,*_=target[key]
        flags={"LIMS1":s1,"LIMS2":s2}
        for ver in versions:
            seen.add((key,ver))
        allowed=[v for v in ("LIMS2","LIMS1") if v in versions and flags[v]=="대상"]
        pick=allowed[0] if allowed else ""
        group="공통" if len(versions)==2 else next(iter(versions))+" 전용"
        values=[]
        for ver in ("LIMS1","LIMS2"):
            rows=versions.get(ver,[])
            labels=list(dict.fromkeys(r[1] for r in rows if r[1]))
            lines=" / ".join(r[2] for r in rows)
            values.extend([" / ".join(labels),lines])
            if len(labels)>1:
                issues.append([ver,table,rows[0][0],"동일 버전 설명 충돌",lines])
        name=versions[pick or next(iter(versions))][0][0]
        result="버전 비대상"
        if pick:
            labels={r[1] for r in versions[pick] if r[1]}
            result="설명 확인 필요" if len(labels)>1 else "대상"
            if result=="대상":
                chosen.append([pick,table,name,next(iter(labels),""),group,"LIMS" if pick=="LIMS1" else "LIMS2"])
        detail.append([table,name,group,pick or "미채택",result,s1,s2,*values])
    for key,(table,s1,s2,*_) in target.items():
        for ver,status in (("LIMS1",s1),("LIMS2",s2)):
            if status=="대상" and (key,ver) not in seen:
                issues.append([ver,table,"","해당 버전 Source 테이블 없음",""])
    for row in issues:
        print("[LIMS 확인]",*row)
    print("LIMS 컬럼 채택",len(chosen),dict(Counter(r[0] for r in chosen)),"확인",len(issues))
    return [
        ("08_LIMS컬럼선정",["시스템","테이블","컬럼","Column 설명","구분","DB 스키마"],chosen),
        ("09_LIMS컬럼대조",["테이블","컬럼","구분","채택 시스템","처리","LIMS1 판정","LIMS2 판정",
                       "LIMS1 설명","LIMS1 출처","LIMS2 설명","LIMS2 출처"],detail),
        ("10_LIMS확인필요",["시스템","테이블","컬럼","사유","출처"],issues)]


def export(path, tables):
    wb=Workbook()
    wb.remove(wb.active)
    for name,header,rows in tables:
        ws=wb.create_sheet(name)
        ws.freeze_panes="C2"
        for idx,values in enumerate([header]+rows,1):
            ws.append(values)
            for j in range(1,len(values)+1):
                cell=ws.cell(idx,j)
                if isinstance(cell.value,str):
                    cell.data_type="s"
                cell.alignment=Alignment(vertical="center",wrap_text=True)
            if name=="06_수집여부비교" and idx>1:
                for j in (3,4,5,6):
                    cell=ws.cell(idx,j)
                    color={"대상":"DDF4E8","제외":"FCE0DA","일치":"E7EFF6","불일치":"FFD778"}.get(cell.value,"FFF1BE")
                    cell.fill=PatternFill("solid",fgColor=color)
        for cell in ws[1]:
            cell.fill=PatternFill("solid",fgColor="174461")
            cell.font=Font(bold=True,color="FFFFFF")
        ws.auto_filter.ref=ws.dimensions
        widths=[18,18,16,16,19,18] if len(header)==6 else [16,34,12,48,20,20,32,36]
        if name.startswith(("07_","08_","09_","10_")):
            widths=[25]*len(header)
        if name=="01_집계요약":
            widths=[20]*8
        if name=="06_수집여부비교":
            widths=[16,34,30,32,16,14,21,21,55,22,38]
        for j,width in enumerate(widths,1):
            ws.column_dimensions[get_column_letter(j)].width=width
    with path.open("xb") as fp:
        wb.save(fp)


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="backslashreplace")
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("master",type=Path)
    parser.add_argument("source",type=Path)
    parser.add_argument("--iteration",type=int,default=1)
    parser.add_argument("--output",type=Path)
    parser.add_argument("--columns",type=Path,help="전체 차수 고객 Source 폴더 또는 xlsx (2번 시트)")
    parser.add_argument("--exclude-col",default="I",help="마스터의 제외 여부 열 직접 지정 (예: K 또는 AA)")
    args=parser.parse_args()
    print(f"수집목록 v8 / 두 목록 합집합 / 원천 정의서 제외 우선 / {Path(__file__).resolve()}",flush=True)
    out=args.output or Path(f"01_ITER{args.iteration}_수집대상테이블_v8.xlsx")
    if out.exists() or out.suffix.lower()!=".xlsx":
        parser.error("기존 파일을 덮어쓰지 않습니다. --output으로 새 xlsx 파일명을 지정하세요.")
    problems=[]
    master=read_sheet(args.master,True,args.iteration,problems,args.exclude_col)
    flags=Counter(norm(row[3]) or "(공란)" for group in master.values() for row in group)
    print("선택한 열 집계:", " / ".join(f"{k} {v}건" for k,v in flags.most_common(10)))
    source=read_sheet(args.source,False,args.iteration,problems)
    inc,exc,missing,stats,comparison,lims_audit=reconcile(master,source,problems)
    for title,group in [("불일치·확인필요",problems),("해당 차수 한쪽만 등록",missing)]:
        print(f"\n[{title}] {len(group)}건")
        for s,t,d,msg,m,r,av,bv in group:
            left = f"{m}행 {av}" if m else "해당 행 없음"
            right = f"{r}행 {bv}" if r else "해당 행 없음"
            print(f"[{d}] {s or '-'} / {t or '-'} | {msg} | 마스터 {left} | 정의서 {right}")
    if not master and not any(r[4] for rows in source.values() for r in rows):
        parser.error("유효한 테이블이 없는 입력 시트가 있습니다. 헤더와 Iteration을 확인하세요.")
    summary=[[s,c["대상"]+c["제외"],c["대상"],c["제외"],c["확인"],c["양쪽"],c["모델링팀만"],c["파이프라인팀만"]] for s,c in sorted(stats.items())]
    summary.append(["합계"]+[sum(row[i] for row in summary) for i in range(1,8)])
    headers=["시스템","테이블명","최종판정","사유","마스터 원본행","정의서 원본행","마스터 시스템=상태","정의서 시스템=상태"]
    cmp_headers=["시스템","테이블명","수집대상테이블마스터 결과","원천수집대상정의서 결과","문서 간 판정","최종판정","마스터 원본행","정의서 원본행","사유","차수별 출처","정의서 원본행별 Iteration"]
    comparison.sort(key=lambda r:({"불일치":0,"확인 필요":1,"일치":2}[r[4]],r[2],r[0],r[1]))
    diff=[r for r in comparison if r[4]=="불일치"]
    print(f"\n[문서 간 판정 불일치] {len(diff)}건")
    for (ma,sb),count in Counter((r[2],r[3]) for r in diff).items():
        print(f"마스터 {ma} | 정의서 {sb} | {count}건")
    both,model_only,pipe_only=summary[-1][-3:]
    print(f"마스터 {both+model_only} / 정의서 {both+pipe_only} / 공통 {both} / 모델링팀만 {model_only} / 파이프라인팀만 {pipe_only}")
    out.parent.mkdir(parents=True,exist_ok=True)
    tables=[("01_집계요약",["시스템","고유 테이블","최종 대상","제외","확인 대상 키","양쪽","모델링팀만","파이프라인팀만"],summary),
                ("02_최종수집대상",headers,inc),("03_제외대상",headers,exc),
                ("04_불일치대상",headers,problems),("05_미매칭대상",headers,missing),
                ("06_수집여부비교",cmp_headers,comparison),
                ("07_LIMS버전별판정",["테이블","LIMS1","LIMS2","대표 시스템","정의서 행","정의서 원본"],lims_audit)]
    if args.columns:
        tables.extend(compare_columns(args.columns,lims_audit,args))
    export(out,tables)
    print(f"\nITER{args.iteration} 합집합 {len(comparison)} / 대상 {len(inc)} / 제외 {len(exc)}")
    print(out.resolve())


if __name__=="__main__":
    main()
