"""LIMS Iteration 0 조회 대상 생성. Python 3.9+, openpyxl.
python 2026-12-22_iter0_lims_union.py "원본.xlsx" --output "02.xlsx"
매핑정의서 생략 시 원본 Column 설명 사용. 코드그룹명 매핑은 추후 별도 진행.
python 2026-12-22_iter0_lims_union.py "원본.xlsx" "LIMS_매핑정의서.xlsx" --output "02.xlsx"
원본 2번 시트에서 대상 선정. LIMS 전용 매핑정의서 3번 시트는 이름 보강용.
"""
import argparse
import re
import unicodedata
from collections import defaultdict, Counter
from pathlib import Path
from tempfile import TemporaryDirectory
from shutil import copyfileobj
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

SOURCE = ["Iteration","Schema","Table","Column","Column 설명"]
MAP = ["원천테이블","원천칼럼(복수 허용)","속성명(한글)"]
TITLES = {1:"LIMS1.0",2:"LIMS2.0"}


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


def show_counts(title, counts):
    print(title, ", ".join(f"{k!r}={v}" for k,v in counts.most_common(15)) or "(없음)")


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


def add(ws,values):
    ws.append(values)
    for j,v in enumerate(values,1):
        if isinstance(v,str) and v.startswith(("=","#")):
            ws.cell(ws.max_row,j).data_type="s"


def run(source,mapping,output,start,diagnose=False):
    if not diagnose and (output.exists() or output.suffix.lower()!=".xlsx"):
        raise ValueError("새 .xlsx 출력 경로를 지정하세요. 원본과 기존 결과는 덮어쓰지 않습니다.")
    if start<1:
        raise ValueError("--start-no는 1 이상이어야 합니다.")
    groups=defaultdict(lambda:defaultdict(list))
    raw=Counter()
    incomplete=[]
    iterations, schemas, lims_iterations, zero_schemas = Counter(),Counter(),Counter(),Counter()
    valid = 0
    for n,(iteration,schema,table,col,desc) in records(source,2,SOURCE):
        iterations[iteration]+=1
        schemas[schema]+=1
        v=version_of(schema)
        if v:
            lims_iterations[iteration]+=1
        if not iteration_zero(iteration):
            continue
        zero_schemas[schema]+=1
        if not v:
            continue
        raw[v]+=1
        if not table or not col:
            incomplete.append(["원본",n,schema,table,col,desc])
            continue
        valid += 1
        groups[key(table,col)][v].append((n,table,col,desc))
    print(f"원본 {sum(iterations.values())}행 / Iteration 0 {sum(zero_schemas.values())}행 / "
          f"LIMS 버전 전체 {sum(lims_iterations.values())}행 / 두 조건 일치 {sum(raw.values())}행 / 유효 키 {valid}행")
    if diagnose or not groups or len(raw)<2:
        show_counts("Iteration 실제값:",iterations)
        show_counts("LIMS 버전별 행의 Iteration:",lims_iterations)
        show_counts("Iteration 0 행의 Schema:",zero_schemas)
        show_counts("Schema의 LIMS 표기:",Counter({k:v for k,v in schemas.items() if "lims" in token(k)}))
        print(f"LIMS1.0 {raw[1]}행 / LIMS2.0 {raw[2]}행 / 키 누락 {len(incomplete)}행 / 중복 제거 후 {len(groups)}개")
    if diagnose:
        return
    if not groups:
        if not zero_schemas:
            cause="Iteration 0에 해당하는 행 없음"
        elif not lims_iterations:
            cause="LIMS 버전과 일치하는 Schema 없음"
        elif not raw:
            cause="LIMS 버전과 Iteration 0의 교집합 없음"
        else:
            cause="해당 행의 Table 또는 Column 값이 모두 누락됨"
        raise SystemExit(f"조회대상 0개: {cause}. 위 실제값과 헤더 위치를 확인하세요. 출력 파일은 생성하지 않았습니다.")
    labels=defaultdict(list)
    if mapping is not None:
        for n,(table,col,name) in records(mapping,3,MAP):
            if not table or not col:
                incomplete.append(["매핑정의서",n,"",table,col,name])
            else:
                labels[key(table,col)].append((n,table,col,name))

    wb=Workbook()
    wb.remove(wb.active)
    def sheet(title,fields):
        w=wb.create_sheet(title)
        add(w,fields)
        return w
    target=sheet("조회대상",["No","시스템","테이블","컬럼","Column 설명","데이터값","고유값 개수"])
    audit_header=["No","테이블","컬럼","채택 Schema","원본 행","원본 Column 설명","한글 속성명","매핑상태"]
    tabs=[sheet(t,audit_header) for t in ("중복대상","LIMS1전용","LIMS2전용")]
    clash=sheet("매핑충돌",["No","테이블","컬럼","정의서 행","속성명(한글)"])
    unmatched=sheet("미매핑",["No","테이블","컬럼","원본 Column 설명","사유"])
    bad=sheet("키누락",["구분","파일 행","Schema","테이블","컬럼","설명 또는 속성명"])
    extra=sheet("정의서에만존재",["정의서 행","원천테이블","원천칼럼","속성명(한글)"])
    trace=sheet("원본대조",["No","원본 행","Schema","테이블","컬럼","원본 Column 설명","채택 여부"])
    stats=sheet("통계",["항목","건수"])
    counts=Counter()
    for no,(k,versions) in enumerate(groups.items(),start):
        v=max(versions)
        # 같은 버전에서는 설명이 있는 첫 행 우선. 키의 순서는 원본 첫 등장 순서.
        selected=next((r for r in versions[v] if r[3]),versions[v][0])
        n,table,col,desc=selected
        candidates=labels.get(k,[])
        names={r[3] for r in candidates if r[3]}
        label=""
        if mapping is None:
            state="원본 사용"
        elif len(names)==1:
            label=next(iter(names))
            state="매핑성공"
        elif len(names)>1:
            state="매핑충돌"
            for line,_,_,name in candidates:
                add(clash,[no,table,col,line,name])
        else:
            state="미매핑"
            add(unmatched,[no,table,col,desc,"속성명 공란" if candidates else "매핑 키 없음"])
        counts[state]+=1
        # --iter0-lims가 이 값을 최종 코드그룹명으로 사용하므로 모호한 이름은 채우지 않는다.
        add(target,[no,"LIMS2" if v == 2 else "LIMS",table,col,desc if mapping is None else label,None,None])
        tab=tabs[0 if len(versions)==2 else v]
        add(tab,[no,table,col,TITLES[v],n,desc,label,state])
        for version,entries in versions.items():
            for line,t,c,d in entries:
                add(trace,[no,line,TITLES[version],t,c,d,"Y" if line==n else "N"])
    for row in incomplete:
        add(bad,row)
    for k,entries in labels.items():
        if k not in groups:
            for row in entries:
                add(extra,row)
    if sum(t.max_row-1 for t in tabs)!=len(groups) or sum(counts.values())!=len(groups):
        raise ValueError("대상 통계 불일치")
    for v in (1,2):
        add(stats,[TITLES[v]+" 원본 행",raw[v]])
        add(stats,[TITLES[v]+" 고유 키",sum(v in vs for vs in groups.values())])
    for tab in tabs:
        add(stats,[tab.title+" 키",tab.max_row-1])
    add(stats,["중복 제거 행",trace.max_row-1-len(groups)])
    add(stats,["LIMS2 조회 키",tabs[0].max_row + tabs[2].max_row - 2])
    add(stats,["LIMS 조회 키",tabs[1].max_row - 1])
    add(stats,["전체 조회 대상 키",len(groups)])
    if mapping is None:
        for ws in (clash, unmatched, extra):
            wb.remove(ws)
        add(stats,["원본 키 누락 행",len(incomplete)])
    else:
        for state in ("매핑성공","매핑충돌","미매핑"):
            add(stats,[state+" 키",counts[state]])
        for kind in ("원본","매핑정의서"):
            add(stats,[kind+" 키 누락 행",sum(r[0]==kind for r in incomplete)])
        add(stats,["정의서에만 존재하는 키",len(labels.keys()-groups.keys())])
    for ws in wb:
        ws.freeze_panes="A2"
        ws.auto_filter.ref=ws.dimensions
        for i,cell in enumerate(ws[1],1):
            cell.font=Font(bold=True,color="FFFFFF")
            cell.fill=PatternFill("solid",fgColor="24476A")
            ws.column_dimensions[get_column_letter(i)].width=14 if cell.value in ("No","원본 행","건수") else 34
    output.parent.mkdir(parents=True,exist_ok=True)
    with TemporaryDirectory(dir=output.parent) as tmp:
        temp=Path(tmp)/"02.xlsx"
        wb.save(temp)
        wb.close()
        check=load_workbook(temp,read_only=True)
        try:
            if check.sheetnames!=wb.sheetnames or check.worksheets[0].max_row!=len(groups)+1:
                raise ValueError("출력 검증 실패")
        finally:
            check.close()
        with temp.open("rb") as inp, output.open("xb") as out:
            try:
                copyfileobj(inp,out)
            except BaseException:
                out.close()
                output.unlink(missing_ok=True)
                raise
    for name,value in list(stats.values)[1:]:
        print(f"{name}: {value}")
    print(f"저장 {output.resolve()}")
    if not all(raw.values()) or len(raw)<2:
        print("주의: 한 버전이 없습니다. 원본의 Iteration, Schema 표기를 확인하세요.")


if __name__=="__main__":
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source",type=Path)
    parser.add_argument("mapping",type=Path,nargs="?")
    parser.add_argument("--diagnose",action="store_true",help="원본 단독 진단. 파일 저장 및 DB 조회 없음")
    parser.add_argument("--output",type=Path,default=Path("ITER0_LIMS_RE/02_ITER0_LIMS_통합조회대상.xlsx"))
    parser.add_argument("--start-no",type=int,default=1)
    args=parser.parse_args()
    run(args.source,args.mapping,args.output,args.start_no,args.diagnose)
