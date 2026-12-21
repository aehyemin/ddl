# ITER1 workbook merge. No DB/LLM/exclusion-list application.
# python 2026-12-21_iter1_merge.py "ITER1_원본" --output "ITER1_취합.xlsx"
# Workbook 2nd sheet, detect actual header among first 10 rows.
import argparse
import time
from bisect import bisect_right
from itertools import islice, chain
from types import SimpleNamespace
from xml.etree import ElementTree as ET
from openpyxl.worksheet.cell_range import CellRange
from openpyxl.cell import WriteOnlyCell
import re
import unicodedata
from collections import Counter, defaultdict
from datetime import date, datetime, timezone
from pathlib import Path
from zipfile import ZipFile
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

FIELDS = [
    "Schema", "Table", "Table 설명", "Column 순서", "Column", "Column 설명",
    "Data Type", "Max Length", "Precision", "Scale", "Nullable(Y/N)",
    "Default", "Computed(Y/N)", "Create Date", "Modifiy Date", "비고", "Iteration",
]
KEYS = ("Schema", "Table", "Column")
ALI = {
    "Schema": ("Schema", "Schema Name", "스키마"),
    "Table": ("Table", "Table Name", "테이블"),
    "Column": ("Column", "Column Name", "컬럼"),
    "Column 순서": ("Column 순서", "Column Order", "Ordinal Position"),
    "Max Length": ("Max Length", "Length"),
    "Nullable(Y/N)": ("Nullable(Y/N)", "Nullable"),
    "Computed(Y/N)": ("Computed(Y/N)", "Computed"),
    "Modifiy Date": ("Modifiy Date", "Modify Date", "Modified Date"),
    "Iteration": ("Iteration", "Iter", "Iteration 구분", "Iteration No"),
}

def blank(x):
    return x is None or isinstance(x, str) and not x.strip()

def norm(x):
    return re.sub(r"\s+", "", str(x or "")).casefold()

def equal_value(x):
    if isinstance(x, (datetime, date)):
        return x.isoformat()
    return str(x).strip()

def merged_lookup(ws, max_header=0):
    # Propagate only explicitly merged cells, not ordinary blanks.
    # Avoid expanding full worksheet ranges into a cell dictionary.
    return list(ws.merged_cells.ranges)

def read_cell(ws, row, col, merges):
    cell = ws.cell(row, col)
    if cell.value is not None:
        return cell.value
    for r in merges:
        if r.min_row <= row <= r.max_row and r.min_col <= col <= r.max_col:
            return ws.cell(r.min_row, r.min_col).value
    return None

def detect_header(ws, merges, forced_row=None, iteration_column=None):
    # Compare lower header row exactly; allow a vertically merged header from upper row.
    alias = {f: {norm(v) for v in ALI.get(f, (f,))} for f in FIELDS}
    if iteration_column:
        alias["Iteration"] = {norm(iteration_column)}
    matches = []
    for row in [forced_row] if forced_row else range(1, min(10, ws.max_row)+1):
        if row > ws.max_row:
            continue
        headers = [norm(read_cell(ws, row, i, merges)) for i in range(1, ws.max_column+1)]
        mapping = {}
        for f, names in alias.items():
            hits = [i for i, h in enumerate(headers, 1) if h in names]
            if len(hits) == 1:
                mapping[f] = hits[0]
        # Iteration sometimes exists in top grouping row with blank subheader.
        if "Iteration" not in mapping and row > 1:
            possible = [i for i,h in enumerate(headers,1)
                        if not h and norm(read_cell(ws,row-1,i,merges)) in alias["Iteration"]]
            if len(possible) == 1:
                mapping["Iteration"] = possible[0]
        if all(f in mapping for f in KEYS):
            matches.append((len(mapping), row, mapping))
    if not matches:
        raise ValueError("Schema/Table/Column 헤더 없음. --header-row 확인")
    _, row, mapping = max(matches, key=lambda x: (x[0], -x[1]))
    missing = [f for f in FIELDS if f not in mapping]
    if missing:
        raise ValueError("헤더 누락 또는 중복: " + ", ".join(missing))
    if len(set(mapping.values())) != len(mapping):
        raise ValueError("한 컬럼에 여러 헤더가 매핑됨")
    return row, mapping

def iter_one(value):
    # Match exact iteration marker, never Iteration 10.
    s = re.sub(r"[\s_-]+", "", str(value or "")).casefold()
    return s in ("iteration1", "iter1", "1", "1.0")

def stream_merges(path,ws):
    merges=[]
    tags="{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    with ZipFile(path) as z,z.open(ws._worksheet_path.lstrip("/")) as fp:
        for _,el in ET.iterparse(fp,events=("end",)):
            if el.tag==tags+"mergeCell":
                merges.append(CellRange(el.get("ref")))
                el.clear()
            elif el.tag in (tags+"c",tags+"row"):
                el.clear()
    return merges

def stream_input(ws,merges,header_row,iteration_column):
    if ws.max_row is None or ws.max_column is None:
        ws.calculate_dimension(force=True)
    nrow,ncol=ws.max_row,ws.max_column
    header_count=min(nrow,header_row if header_row is not None else 10)
    rows=enumerate(ws.iter_rows(max_col=ncol),1)
    prefix=list(islice(rows,header_count))
    class HeaderView:
        max_row=nrow
        max_column=ncol
        def cell(self,r,c):
            if 1<=r<=len(prefix) and 1<=c<=ncol:
                return prefix[r-1][1][c-1]
            return SimpleNamespace(value=None)
    h,mp=detect_header(HeaderView(),merges,header_row,iteration_column)
    # Build column intervals for merged cells, avoiding scanning every merge per blank.
    index={}
    for col in set(mp.values()):
        ranges=sorted((r.min_row,r.max_row,r.min_col) for r in merges if r.min_col<=col<=r.max_col)
        index[col]=([r[0] for r in ranges],ranges)
    needed={ (r.min_row,r.min_col) for r in merges if any(r.min_col<=col<=r.max_col for col in mp.values()) }
    anchors_by_row={}
    for r,c in needed: anchors_by_row.setdefault(r,[]).append(c)
    cache={}
    def anchor(row,col):
        starts,ranges=index[col]
        idx=bisect_right(starts,row)-1
        if idx>=0:
            start,end,ac=ranges[idx]
            if row<=end:return start,ac
        return row,col
    def consume():
        for i,cells in chain(prefix,rows):
            for col in anchors_by_row.get(i,[]):
                cache[(i,col)]=cells[col-1].value
            if i<=h:continue
            def value(col):
                v=cells[col-1].value
                return v if v is not None else cache.get(anchor(i,col))
            yield i,cells,value,anchor
    return h,mp,consume()

def parse_file(path, sheet_num, header_row, iteration_column):
    wb = load_workbook(path, data_only=True, read_only=True)
    try:
        if "01_취합요약" in wb.sheetnames and "02_취합결과" in wb.sheetnames:
            raise ValueError("이 프로그램의 기존 취합 산출물입니다. 원본 파일만 사용하세요.")
        if sheet_num > len(wb.worksheets):
            raise ValueError(f"{sheet_num}번 시트 없음")
        ws = wb.worksheets[sheet_num-1]
        merges = stream_merges(path,ws)
        h, mapping, stream = stream_input(ws, merges, header_row, iteration_column)
        stats = Counter()
        valid, bad = [], []
        for i,cells,value,_ in stream:
            # Entirely empty physical rows should not become records via merged cells.
            if (i-h)%5000==0: print(f'  {path.name}: {i-h}행 읽음',flush=True)
            if all(blank(cells[j-1].value) for j in mapping.values()):
                continue
            values = {f: value(j) for f,j in mapping.items()}
            stats["읽은 행"] += 1
            if not iter_one(values["Iteration"]):
                stats["Iteration 1 외(공란 포함)"] += 1
                continue
            stats["Iteration 1"] += 1
            record = {**values, "원본파일": path.name, "원본경로":str(path.resolve()), "원본시트": ws.title, "원본행": i}
            if any(blank(values[f]) for f in KEYS):
                stats["식별키 오류"] += 1
                bad.append({**record, "오류":"Schema/Table/Column 공란"})
            else:
                valid.append(record)
        return valid, bad, {"원본파일":path.name, "원본시트":ws.title,
                            "헤더행":h, **{f:stats[f] for f in ("읽은 행","Iteration 1 외(공란 포함)","Iteration 1","식별키 오류")}}
    finally:
        wb.close()

def parse_modified(value):
    if blank(value):
        return None
    if isinstance(value, datetime):
        dt = value
    elif isinstance(value, date):
        dt = datetime.combine(value, datetime.min.time())
    else:
        raw = str(value).strip()
        # Deliberately do not guess month/day order.
        if not re.match(r"^\d{4}[-/.]\d{1,2}[-/.]\d{1,2}", raw):
            return None
        raw = re.sub(r"^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})",
                     lambda m: f"{int(m[1]):04d}-{int(m[2]):02d}-{int(m[3]):02d}", raw)
        try:
            dt = datetime.fromisoformat(raw)
        except ValueError:
            return None
    if dt.tzinfo is not None:
        dt = dt.astimezone(timezone.utc).replace(tzinfo=None)
    return dt

def comparable(r, f):
    v = r[f]
    if blank(v):
        return ""
    if f in ("Table 설명", "Column 설명"):
        # 비교에만 사용. 원본 작성 문자열 및 결과값을 바꾸지 않는다.
        value=unicodedata.normalize("NFC",str(v)).replace("\u200b","").replace("\ufeff","")
        return re.sub(r"\s+"," ",value).strip()
    if f in ("Create Date", "Modifiy Date"):
        dt = parse_modified(v)
        if dt is not None:
            return dt.isoformat()
    return equal_value(v)

def table_description_votes(grouped):
    # 테이블별 실제 원본 파일 1개당 최대 1표. 파일 내 설명 충돌은 기권하되 분모에는 포함.
    tables = defaultdict(lambda: defaultdict(dict))
    for key,rows in grouped.items():
        for r in rows:
            value=comparable(r,"Table 설명")
            if value:
                file_id=r.get("원본경로",r["원본파일"])
                tables[key[:2]][file_id].setdefault(value,r)
    results, audit = {}, []
    for key,files in tables.items():
        tally=Counter()
        sources=defaultdict(list)
        all_values=set()
        for path,values in files.items():
            all_values.update(values)
            if len(values)==1:
                value, r=next(iter(values.items()))
                tally[value]+=1
                sources[value].append(r)
        total=len(files)
        abstain=sum(len(values)!=1 for values in files.values())
        winner,count=tally.most_common(1)[0] if tally else ("",0)
        majority = bool(winner and count*2>total)
        result={"winner":winner if majority else "", "count":count if majority else 0,
                "total":total,"abstain":abstain,
                "source":sources[winner][0] if majority else None}
        results[key]=result
        if len(all_values)>1:
            for value in sorted(all_values):
                audit.append({"Schema":key[0],"Table":key[1],"설명 비교값":value,
                              "득표":tally[value],"비공란 파일수":total,"파일 내 충돌 기권":abstain,
                              "과반수": "Y" if majority and winner==value else "N",
                              "득표 원본파일":", ".join(r["원본파일"] for r in sources[value])})
    return results,audit

def merge_records(records, case_sensitive=False):
    # DB Create/Modify Date는 담당자 작성일이 아니므로 내용 비교 및 채택 기준에서 제외.
    grouped = defaultdict(list)
    for r in records:
        key = tuple(str(r[f]).strip() for f in KEYS)
        if not case_sensitive:
            key = tuple(v.casefold() for v in key)
        grouped[key].append(r)
    votes, vote_audit = table_description_votes(grouped)
    clean, conflicts, duplicates, provenance = [], [], [], []
    conflict_keys = unresolved = supplemented = date_keys = resolved_table_desc = majority_resolved = 0
    date_fields = ("Create Date", "Modifiy Date")
    content_fields = [f for f in FIELDS if f not in (*KEYS,"Iteration",*date_fields)]
    # 작성 충실도는 Data Type까지의 컬럼 단위 작성정보만 비교. 뒤의 선택/타입별 메타정보는 점수에서 제외.
    priority_fields = ("Column 순서", "Column 설명", "Data Type")
    for key, rows in grouped.items():
        vote=votes.get(key[:2],{})
        vote_scope="테이블"
        if not vote.get("winner"):
            # 다른 컬럼의 설명과 혼재하여 테이블 단위 투표가 기권된 경우,
            # 동일 컬럼 내 원본별 1표로 과반수 확인.
            local_votes,_=table_description_votes({key:rows})
            local_vote=local_votes.get(key[:2],{})
            if local_vote.get("winner"):
                vote=local_vote
                vote_scope="컬럼"
        majority_used=False
        # 값이 가장 많이 채워진 원본 행을 대표로 사용. 동률은 입력 순서.
        rep = max(range(len(rows)),key=lambda i:sum(bool(comparable(rows[i],f)) for f in priority_fields))
        order = [rep]+[i for i in range(len(rows)) if i!=rep]
        combined = {f: rows[rep][f] for f in KEYS}
        combined["Iteration"] = "Iteration 1"
        used = defaultdict(list)
        used[rep].extend(KEYS)
        difference, unresolved_fields, fill_fields, date_difference, auto_fields = [], [], [], [], []
        # Table 설명만 채운 행보다 실제 컬럼 메타데이터를 작성한 행을 우선한다.
        # Data Type이 없더라도 유일하게 가장 많은 핵심 컬럼정보가 작성된 행은 우선 채택 가능.
        scores = [sum(bool(comparable(r,f)) for f in priority_fields) for r in rows]
        high = max(scores)
        best = [i for i,score in enumerate(scores) if score==high]
        # 최고 작성 충실도 행이 여러 개여도 모두 같은 비공란 Table 설명이면 채택.
        best_table_desc={comparable(rows[i],"Table 설명") for i in best}
        authoritative = best[0] if high>0 and len(best_table_desc)==1 and "" not in best_table_desc else None
        for f in content_fields:
            present = [i for i in order if comparable(rows[i],f)!=""]
            if not present:
                combined[f] = None
                continue
            if len({comparable(rows[i],f) for i in present}) > 1:
                difference.append(f)
                if f == "Table 설명" and authoritative is not None and authoritative in present:
                    combined[f] = rows[authoritative][f]
                    used[authoritative].append(f)
                    auto_fields.append(f)
                    continue
                if f == "Table 설명" and vote.get("winner"):
                    chosen = next((i for i in present if comparable(rows[i],f)==vote["winner"]),None)
                    if chosen is not None:
                        combined[f]=rows[chosen][f]
                        used[chosen].append(f)
                    else:
                        # Table 설명은 테이블 수준 속성. 과반수 원본의 실제 값과 위치를 기록.
                        combined[f]=vote["source"][f]
                    majority_used=True
                    auto_fields.append(f)
                    continue
                unresolved_fields.append(f)
                combined[f] = None
                continue
            if len(present) < len(rows):
                fill_fields.append(f)
            chosen = present[0]
            combined[f] = rows[chosen][f]
            used[chosen].append(f)
        for f in date_fields:
            present = [i for i in order if not blank(rows[i][f])]
            if len({comparable(rows[i],f) for i in present})>1:
                date_difference.append(f)
            # 대표 행의 날짜를 우선 보존, 공란인 경우 첫 번째 비공란 원본 날짜 사용.
            if present:
                combined[f] = rows[present[0]][f]
                used[present[0]].append(f)
            else:
                combined[f] = None
        if date_difference:
            date_keys += 1
        if difference:
            conflict_keys += 1
        if auto_fields:
            resolved_table_desc += 1
        if majority_used:
            majority_resolved += 1
        if unresolved_fields:
            unresolved += 1
            reason = "서로 다른 비공란 작성값: 수동검토"
        else:
            clean.append(combined)
            reason = (f"Table 설명 {vote_scope} 단위 원본 파일 과반수 채택" if majority_used else
                      "작성 완료 행의 Table 설명 우선 채택" if auto_fields else
                      "공란 보완" if fill_fields else
                      "동일 내용 중복" if len(rows)>1 else "단일 행")
        if fill_fields:
            supplemented += 1
        for i,r in enumerate(rows):
            status = "미확정" if unresolved_fields else "채택/보완" if used[i] else "미채택"
            tracking = {"처리상태":status,"처리사유":reason,
                        "충돌컬럼":", ".join(difference),
                        "미확정컬럼":", ".join(unresolved_fields),
                        "자동해결컬럼":", ".join(auto_fields),
                        "작성충실도":scores[i],
                        "다수결채택": "Y" if majority_used else "",
                        "다수결범위": vote_scope if majority_used else "",
                        "Table설명_과반수득표":f"{vote.get('count',0)}/{vote.get('total',0)}" if vote.get("winner") else "",
                        "다수결설명출처":(f"{vote['source']['원본파일']} / {vote['source']['원본시트']} / {vote['source']['원본행']}행" if majority_used else ""),
                        "충돌값_원문표기":"; ".join(f"{f}={repr(r[f])[:1000]}" for f in difference),
                        "충돌값_비교표기":"; ".join(f"{f}={repr(comparable(r,f))[:1000]}" for f in difference),
                        "공란보완컬럼":", ".join(fill_fields),
                        "날짜차이컬럼":", ".join(date_difference),
                        "채택값출처컬럼":", ".join(used[i]) if not unresolved_fields else ""}
            provenance.append({**{f:r[f] for f in KEYS},
                               **{f:r[f] for f in ("원본파일","원본시트","원본행")},
                               **tracking})
            if len(rows)>1:
                duplicates.append({**r,**tracking})
            if difference:
                conflicts.append({**r,**tracking})
    return clean, conflicts, duplicates, provenance, len(grouped), conflict_keys, unresolved, supplemented, date_keys, resolved_table_desc, majority_resolved, vote_audit


def write_sheet(wb, title, headers, records):
    ws = wb.create_sheet(title)
    ws.append(headers)
    for c in ws[1]:
        c.fill = PatternFill("solid",fgColor="24476A")
        c.font = Font(bold=True,color="FFFFFF")
    for i, item in enumerate(records,2):
        vals = [item.get(h) for h in headers]
        ws.append(vals)
        for j,v in enumerate(vals,1):
            if isinstance(v,str):
                ws.cell(i,j).data_type = "s"  # Default/description strings are not Excel formulas.
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for j,h in enumerate(headers,1):
        ws.column_dimensions[get_column_letter(j)].width = 35 if h in ("Table 설명","Column 설명","비고","Default","충돌컬럼","오류") else 22
    return ws

def write_sheet_fast(wb,title,headers,records):
    print(f"시트 저장 준비: {title} ({len(records)}행)",flush=True)
    ws=wb.create_sheet(title)
    ws.freeze_panes="A2"
    ws.auto_filter.ref=f"A1:{get_column_letter(len(headers))}{len(records)+1}"
    for j,h in enumerate(headers,1):
        ws.column_dimensions[get_column_letter(j)].width=35 if h in ("Table 설명","Column 설명","비고","Default","충돌컬럼","오류") else 22
    head=[]
    for h in headers:
        c=WriteOnlyCell(ws,value=h);c.data_type="s"
        c.fill=PatternFill("solid",fgColor="24476A");c.font=Font(bold=True,color="FFFFFF")
        head.append(c)
    ws.append(head)
    for item in records:
        vals=[]
        for h in headers:
            v=item.get(h)
            if isinstance(v,str):
                c=WriteOnlyCell(ws,value=v);c.data_type="s";vals.append(c)
            else: vals.append(v)
        ws.append(vals)
    return ws

def main():
    ap = argparse.ArgumentParser(description="ITER1 다중 Excel 통합/중복/충돌 검사")
    ap.add_argument("inputs", nargs="+", type=Path, help="원본 폴더 또는 개별 xlsx 파일들")
    ap.add_argument("--output",type=Path,default=Path("ITER1_취합.xlsx"))
    ap.add_argument("--sheet",type=int,default=2,help="시트 번호(1부터)")
    ap.add_argument("--header-row",type=int,help="실제 상세 헤더 행 번호(1부터)")
    ap.add_argument("--iteration-column",help="Iteration 헤더명이 다를 때 실제 이름")
    ap.add_argument("--case-sensitive",action="store_true",help="식별키 대소문자 구분")
    args = ap.parse_args()
    started=time.monotonic()
    if args.sheet<1 or args.header_row is not None and args.header_row<1:
        ap.error("시트와 헤더 행 번호는 1 이상이어야 합니다.")
    if args.output.suffix.lower()!=".xlsx" or args.output.exists():
        ap.error("새 .xlsx 출력 파일명을 지정하세요.")
    paths = []
    for p in args.inputs:
        if p.is_dir():
            paths.extend(sorted((f for f in p.iterdir() if f.is_file() and f.suffix.lower()==".xlsx" and not f.name.startswith("~$")),key=lambda f:f.name.casefold()))
        elif p.is_file() and p.suffix.lower()==".xlsx" and not p.name.startswith("~$"):
            paths.append(p)
        else:
            ap.error(f"xlsx 파일 또는 폴더가 아닙니다: {p}")
    paths = list(dict.fromkeys(p.resolve() for p in paths))
    if not paths:
        ap.error("입력 xlsx 없음")
    if args.output.resolve() in paths:
        ap.error("출력과 입력 경로 중복")
    records, bad, stats = [], [], []
    for p in paths:
        print(f'읽는 중: {p.name}',flush=True)
        try:
            v,b,s = parse_file(p,args.sheet,args.header_row,args.iteration_column)
        except Exception as e:
            raise ValueError(f"{p.name}: {e}") from e
        records.extend(v); bad.extend(b); stats.append(s)
        print(f"{p.name}: Iteration 1 {s['Iteration 1']}행 / 키오류 {len(b)}행")
    print('중복 통합 및 충돌 검토 중...',flush=True)
    clean, conflicts, duplicates, provenance, unique, conflict_count, unresolved, supplemented, date_keys, resolved_table_desc, majority_resolved, vote_audit = merge_records(records,args.case_sensitive)
    metrics = [
        ("입력 파일 수",len(paths)), ("읽은 행",sum(s["읽은 행"] for s in stats)),
        ("Iteration 1 외(공란 포함)",sum(s["Iteration 1 외(공란 포함)"] for s in stats)),
        ("Iteration 1",len(records)+len(bad)), ("식별키 오류 행",len(bad)),
        ("유효 원본 행",len(records)), ("고유 후보 수",unique),
        ("중복 초과 행",len(records)-unique), ("취합 완료 후보",len(clean)),
        ("공란 보완 후보",supplemented), ("비공란 내용 충돌 후보(채택 포함)",conflict_count), ("작성값 미확정 후보",unresolved), ("Table 설명 자동 채택 후보(전체)",resolved_table_desc), ("Table 설명 다수결 채택 후보",majority_resolved), ("작성 충실도 기준 Table 설명 채택 후보",resolved_table_desc-majority_resolved), ("DB 날짜 차이 후보(검토 제외)",date_keys),
    ]
    # 고유 테이블 수는 DB 수집 성공 수가 아니라 메타데이터 취합 기준.
    def sys_key(value):
        v=str(value).strip()
        return v if args.case_sensitive else v.casefold()
    system_stats={}
    for r in records:
        k=sys_key(r["Schema"])
        item=system_stats.setdefault(k,{"시스템":str(r["Schema"]).strip(),"입력 테이블":set(),"취합 테이블":set(),"취합 컬럼 수":0})
        item["입력 테이블"].add(sys_key(r["Table"]))
    for r in clean:
        item=system_stats[sys_key(r["Schema"])]
        item["취합 테이블"].add(sys_key(r["Table"]))
        item["취합 컬럼 수"]+=1
    sys_rows=[{"시스템":i["시스템"],"ITER1 입력 고유 테이블 수":len(i["입력 테이블"]),
               "취합 완료 고유 테이블 수":len(i["취합 테이블"]),
               "취합 결과 없는 테이블 수":len(i["입력 테이블"]-i["취합 테이블"]),
               "취합 컬럼 수":i["취합 컬럼 수"]} for k,i in sorted(system_stats.items())]
    metrics.extend([("ITER1 입력 시스템 수",len(sys_rows)),
                    ("ITER1 입력 고유 테이블 수",sum(i["ITER1 입력 고유 테이블 수"] for i in sys_rows)),
                    ("취합 완료 고유 테이블 수",sum(i["취합 완료 고유 테이블 수"] for i in sys_rows))])
    wb=Workbook(write_only=True)
    summary=write_sheet_fast(wb,"01_취합요약",["항목","값"],[{"항목":k,"값":v} for k,v in metrics])
    # Second worksheet merges nonblank fields; unresolved keys are kept in conflict sheet.
    write_sheet_fast(wb,"02_취합결과",FIELDS,clean)
    source_cols=["원본파일","원본시트","원본행"]
    write_sheet_fast(wb,"03_충돌검토",FIELDS+source_cols+["처리상태","처리사유","충돌컬럼","미확정컬럼","자동해결컬럼","작성충실도","다수결채택","다수결범위","Table설명_과반수득표","다수결설명출처","충돌값_원문표기","충돌값_비교표기","공란보완컬럼","날짜차이컬럼","채택값출처컬럼"],conflicts)
    write_sheet_fast(wb,"04_중복내역",FIELDS+source_cols+["처리상태","처리사유","충돌컬럼","미확정컬럼","자동해결컬럼","작성충실도","다수결채택","다수결범위","Table설명_과반수득표","다수결설명출처","충돌값_원문표기","충돌값_비교표기","공란보완컬럼","날짜차이컬럼","채택값출처컬럼"],duplicates)
    write_sheet_fast(wb,"05_입력오류",FIELDS+source_cols+["오류"],bad)
    write_sheet_fast(wb,"06_파일별통계",["원본파일","원본시트","헤더행","읽은 행","Iteration 1 외(공란 포함)","Iteration 1","식별키 오류"],stats)
    write_sheet_fast(wb,"07_출처",list(KEYS)+source_cols+["처리상태","처리사유","충돌컬럼","미확정컬럼","자동해결컬럼","작성충실도","다수결채택","다수결범위","Table설명_과반수득표","다수결설명출처","충돌값_원문표기","충돌값_비교표기","공란보완컬럼","날짜차이컬럼","채택값출처컬럼"],provenance)
    write_sheet_fast(wb,"08_시스템별수집",["시스템","ITER1 입력 고유 테이블 수","취합 완료 고유 테이블 수","취합 결과 없는 테이블 수","취합 컬럼 수"],sys_rows)
    write_sheet_fast(wb,"09_Table설명투표",["Schema","Table","설명 비교값","득표","비공란 파일수","파일 내 충돌 기권","과반수","득표 원본파일"],vote_audit)
    print('최종 엑셀 저장 및 검증 중...',flush=True)
    made=False
    try:
        with args.output.open("xb") as f:
            made=True
            wb.save(f)
        with ZipFile(args.output) as z:
            if z.testzip() is not None:
                raise ValueError("출력 Excel ZIP 검사 실패")
        check=load_workbook(args.output,read_only=True)
        try:
            if check.sheetnames!=wb.sheetnames:
                raise ValueError("출력 Excel 시트 검사 실패")
        finally:
            check.close()
    except Exception:
        if made:
            args.output.unlink(missing_ok=True)
        raise
    finally:
        wb.close()
    print(f"완료: {args.output} / 고유후보 {unique} / 취합 {len(clean)} / 공란보완 {supplemented} / 충돌 {conflict_count} / 미확정 {unresolved} / 키오류 {len(bad)} / {time.monotonic()-started:.1f}s",flush=True)

if __name__ == "__main__":
    main()
