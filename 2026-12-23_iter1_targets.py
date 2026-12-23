"""수집 대상 마스터 2번 시트와 원천 정의서 3번 시트를 대조한다.
python 2026-12-23_iter1_targets.py "master.xlsx" "source.xlsx" --output "01_ITER1_수집대상테이블.xlsx"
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


def find_exclusion(ws, rows, header, keys, override):
    # 헤더가 여러 행에 나뉘어도 실제 데이터 첫 행을 건너뛰지 않는다.
    candidates = {}
    nearby = []
    for i in range(max(1,header-5), min(len(rows),header+5)+1):
        row = rows[i-1]
        if i>header and re.fullmatch(r"(?:ITERATION|ITER)?[-_]?\d+(?:\.0)?",row[keys[2]-1]):
            break
        for j,v in enumerate(row,1):
            if j in keys:
                continue
            # 수집대상_제외_및_추가여부 등 구분 기호가 포함된 표기도 허용
            name=re.sub("[^가-힣A-Z0-9]", "",v)
            if not any(word in name for word in ("제외","추가","수집대상")):
                continue
            raw=clean(ws.cell(i,j).value)
            entry=f"{get_column_letter(j)}{i}={raw[:80]!r}"
            nearby.append(entry)
            if re.fullmatch(r"수집대상제외(?:여부)?(?:(?:및|또는)?추가(?:여부)?)?",name):
                candidates.setdefault(j,[]).append(entry)
            elif i>1 and name in ("제외","제외여부","제외및추가여부") and rows[i-2][j-1]=="수집대상":
                candidates.setdefault(j,[]).append(entry)
    if override:
        col=column_index_from_string(override.strip().upper())
        if col>ws.max_column or col in keys:
            raise ValueError("--exclude-col 열이 범위를 벗어나거나 다른 필수 열과 겹칩니다.")
        print(f"제외 기준 열 직접 지정 {get_column_letter(col)} / {header}행 값 {ws.cell(header,col).value!r}")
    elif len(candidates)==1:
        col=next(iter(candidates))
        print("제외 기준 열",get_column_letter(col),"/ 인식한 헤더",", ".join(candidates[col]))
    else:
        print(f"[헤더 진단] {ws.title} / 기본 헤더 {header}행")
        print("주변 셀:", " | ".join(nearby) or "관련 문구 없음")
        raise ValueError("제외 기준 열을 하나로 확정할 수 없습니다. 명령어 끝에 --exclude-col K 처럼 실제 열 문자를 지정하세요.")
    return col


def read_sheet(path, master, iteration, problems, override=None):
    book = load_workbook(path, data_only=True)
    grouped = defaultdict(list)
    index = 2 if master else 3
    label = "마스터" if master else "정의서"
    fields = (["SystemName", "TableName", "Iteration", "수집대상 제외 및 추가여부"]
              if master else ["시스템", "테이블명", "수집여부"])
    try:
        if len(book.worksheets) < index:
            raise ValueError(f"{path.name}에 {index}번 시트 없음")
        ws = book.worksheets[index-1]
        required = list(map(norm, fields[:3]))
        rows = [[norm(x).lstrip("-–·") for x in row]
                for row in ws.iter_rows(max_row=min(80,ws.max_row), values_only=True)]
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
                    cols.append(find_exclusion(ws,rows,n,cols,override))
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
            if master and list(map(norm, vals[:3]))==required:
                continue
            s,t,status = vals[0],vals[1],vals[-1]
            def issue(msg):
                problems.append([s,t,"확인",msg,str(i) if master else "",str(i) if not master else "",
                                 status if master else "",status if not master else ""])
            if master:
                marker = re.sub(r"[-_]", "", norm(vals[2]))
                if marker not in {f"ITERATION{iteration}",f"ITER{iteration}",str(iteration),f"{iteration}.0"}:
                    if (s or t) and not re.fullmatch(r"(?:ITERATION|ITER)?\d+(?:\.0)?",marker):
                        issue("Iteration 공란 또는 형식 확인: "+vals[2])
                    continue
            try:
                key, table = parse_key(s,t)
            except ValueError as exc:
                issue(str(exc))
                continue
            grouped[key].append((i,s,table,status))
        print(f"{label} 유효 행 {sum(map(len,grouped.values())):,} / 고유 테이블 {len(grouped):,}")
        return grouped
    finally:
        book.close()


def describe(rows, status=False):
    if status:
        return " / ".join(dict.fromkeys(s+"="+(v or "(공란)") for i,s,t,v in rows))
    return ", ".join(str(i) for i,s,t,v in rows)


def reconcile(master, source, problems):
    included, excluded, missing = [], [], []
    stats = defaultdict(Counter)
    for (sys,table), m in sorted(master.items()):
        src = list(source.get((sys,table),[]))
        notes = []
        if sys=="LIMS":
            for version in ("LIMS1","LIMS2"):
                src.extend(source.get((version,table),[]))
            if any(system(r[1])!="LIMS" for r in src) and not {"LIMS1","LIMS2"}.issubset({system(r[1]) for r in src}):
                notes.append("LIMS 한 버전만 정의됨")
        elif sys in ("LIMS1","LIMS2"):
            general = source.get(("LIMS",table),[])
            if general:
                notes.append("LIMS 공통 정의 함께 적용")
                src.extend(general)
        a,b = ({norm(r[3]) for r in rows} for rows in (m,src))
        if sys not in SYSTEMS:
            notes.append("시스템명 확인")
        if len(m)>1:
            notes.append("마스터 중복")
        if len({system(r[1]) for r in src})<len(src):
            notes.append("정의서 중복")
        if "제외" in a and a-{"제외"}:
            notes.append("마스터 내 판정 충돌")
        if {"대상","제외"} <= b:
            notes.append("정의서 내 판정 충돌")
        if src and (("제외" in a and "대상" in b) or ("제외" not in a and "제외" in b)):
            notes.append("문서 간 판정 불일치")
        if a-{"","추가","제외","대상","-"}:
            notes.append("마스터 상태 확인")
        if b-{"대상","제외"}:
            notes.append("정의서 수집여부 공란 또는 기타")
        if not src:
            notes.append("정의서 미등록")
        reason = " + ".join(title for title,flags in (("마스터 제외",a),("정의서 제외",b)) if "제외" in flags)
        result = "제외" if reason else "대상"
        row = [sys,m[0][2],result," / ".join(([reason] if reason else [])+notes),
               describe(m),describe(src),describe(m,True),describe(src,True)]
        (excluded if reason else included).append(row)
        stats[sys][result]+=1
        if not src:
            missing.append(row)
            stats[sys]["미등록"]+=1
        if notes and notes!=["정의서 미등록"]:
            problems.append(row)
            stats[sys]["확인"]+=1
    return included,excluded,missing,stats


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
        for cell in ws[1]:
            cell.fill=PatternFill("solid",fgColor="174461")
            cell.font=Font(bold=True,color="FFFFFF")
        ws.auto_filter.ref=ws.dimensions
        widths=[18,18,16,16,19,18] if len(header)==6 else [16,34,12,48,20,20,32,36]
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
    parser.add_argument("--exclude-col",help="마스터의 제외 여부 열 직접 지정 (예: K 또는 AA)")
    args=parser.parse_args()
    print("수집목록 v3 / 다단 헤더 및 열 직접 지정 지원")
    out=args.output or Path(f"01_ITER{args.iteration}_수집대상테이블.xlsx")
    if out.exists() or out.suffix.lower()!=".xlsx":
        parser.error("기존 파일을 덮어쓰지 않습니다. --output으로 새 xlsx 파일명을 지정하세요.")
    problems=[]
    master=read_sheet(args.master,True,args.iteration,problems,args.exclude_col)
    flags=Counter(norm(row[3]) or "(공란)" for group in master.values() for row in group)
    print("선택한 열 집계:", " / ".join(f"{k} {v}건" for k,v in flags.most_common(10)))
    if not flags.get("제외"):
        print("[확인] 해당 Iteration 마스터에서 제외 0건. 열 위치를 확인하세요.")
    source=read_sheet(args.source,False,args.iteration,problems)
    inc,exc,missing,stats=reconcile(master,source,problems)
    for title,group in [("불일치·확인필요",problems),("정의서 미등록",missing)]:
        print(f"\n[{title}] {len(group)}건")
        for s,t,d,msg,m,r,av,bv in group:
            left = f"{m}행 {av}" if m else "해당 행 없음"
            right = f"{r}행 {bv}" if r else "해당 행 없음"
            print(f"[{d}] {s or '-'} / {t or '-'} | {msg} | 마스터 {left} | 정의서 {right}")
    if not master or not source:
        parser.error("유효한 테이블이 없는 입력 시트가 있습니다. 헤더와 Iteration을 확인하세요.")
    summary=[[s,c["대상"]+c["제외"],c["대상"],c["제외"],c["확인"],c["미등록"]] for s,c in sorted(stats.items())]
    summary.append(["합계"]+[sum(row[i] for row in summary) for i in range(1,6)])
    headers=["시스템","테이블명","최종판정","사유","마스터 원본행","정의서 원본행","마스터 시스템=상태","정의서 시스템=상태"]
    out.parent.mkdir(parents=True,exist_ok=True)
    export(out,[("01_집계요약",["시스템","고유 테이블","최종 대상","제외","확인 대상 키","정의서 미등록"],summary),
                ("02_최종수집대상",headers,inc),("03_제외대상",headers,exc),
                ("04_불일치대상",headers,problems),("05_미매칭대상",headers,missing)])
    print(f"\nITER{args.iteration} 고유 {len(master)} / 대상 {len(inc)} / 제외 {len(exc)}")
    print(out.resolve())


if __name__=="__main__":
    main()
