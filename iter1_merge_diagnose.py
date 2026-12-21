# ITER1 missing-table diagnosis. Requires original merge script in the same directory.
# python iter1_merge_diagnose.py "원본폴더" "01_ITER1_취합.xlsx" --table "TABLE_NAME"
import argparse
import importlib.util
from collections import Counter
from pathlib import Path
from openpyxl import Workbook, load_workbook

def load_merge():
    p=Path(__file__).resolve().with_name("2026-12-21_iter1_merge.py")
    if not p.is_file(): raise FileNotFoundError("2026-12-21_iter1_merge.py must be in the same folder")
    spec=importlib.util.spec_from_file_location("iter1_merge_diagnostic_base",p)
    m=importlib.util.module_from_spec(spec);spec.loader.exec_module(m)
    return m

def main():
    ap=argparse.ArgumentParser(description="Explain a missing ITER1 table using current merge logic; never edit sources")
    ap.add_argument("source",type=Path,help="원본 파일 또는 원본 엑셀 폴더")
    ap.add_argument("merged",type=Path,help="현재 취합 엑셀")
    ap.add_argument("--table",required=True)
    ap.add_argument("--system",help="선택. 지정하지 않으면 모든 시스템 검색")
    ap.add_argument("--sheet",type=int,default=2)
    ap.add_argument("--header-row",type=int)
    ap.add_argument("--iteration-column")
    ap.add_argument("--case-sensitive",action="store_true")
    ap.add_argument("--output",type=Path,default=Path("ITER1_누락진단.xlsx"))
    a=ap.parse_args()
    if a.sheet<1 or (a.header_row is not None and a.header_row<1): ap.error("시트/헤더 번호는 1 이상")
    if not a.table.strip(): ap.error("테이블명 공란")
    m=load_merge()
    def norm(v):
        s=str(v).strip() if v is not None else ""
        return s if a.case_sensitive else s.casefold()
    def key(r): return tuple(norm(r.get(k)) for k in m.KEYS)
    def in_scope(table,system):
        # Also look for schema-qualified spellings; replay retains the original keys.
        tv=norm(table);want=norm(a.table)
        return bool(tv and (tv==want or tv.rsplit(".",1)[-1]==want.rsplit(".",1)[-1])
                    and (not a.system or norm(system)==norm(a.system)))
    def fill_text(cell):
        if cell.fill.patternType!="solid": return ""
        color=cell.fill.fgColor
        return str(color.type)+":"+str(color.value)+(f" tint={color.tint}" if color.tint else "")
    def safe_repr(x): return repr(x)
    paths=sorted(p.resolve() for p in a.source.glob("*.xlsx") if not p.name.startswith("~$")) if a.source.is_dir() else [a.source.resolve()]
    paths=[p for p in paths if p!=a.merged.resolve() and p!=a.output.resolve()]
    if not paths: ap.error("원본 엑셀 없음")
    if a.output.exists() or a.output.suffix.lower()!=".xlsx": ap.error("새 .xlsx 출력 파일 지정")
    # Current reviewed merged workbook: named sheet preferred, otherwise a unique key-header sheet.
    with_book=load_workbook(a.merged,data_only=True,read_only=True)
    actual={};actual_rows=[]
    try:
        if "02_취합결과" in with_book.sheetnames:
            ws=with_book["02_취합결과"]
        else:
            candidates=[ws for ws in with_book.worksheets if all(list(next(ws.values,())).count(k)==1 for k in m.KEYS)]
            if len(candidates)!=1: raise ValueError("취합 결과 시트를 유일하게 찾지 못함")
            ws=candidates[0]
        rr=iter(ws.values);headers=list(next(rr))
        for i,row in enumerate(rr,2):
            r=dict(zip(headers,row))
            if in_scope(r.get("Table"),r.get("Schema")):
                actual_rows.append({"취합 행":i,**{f:r.get(f) for f in m.FIELDS}})
                actual.setdefault(key(r),[]).append(i)
    finally: with_book.close()
    raw=[];valid=[];files=[]
    for path in paths:
        wb=None;fw=None;file_raw=[];file_valid=[]
        try:
            wb=load_workbook(path,data_only=True)
            if a.sheet>len(wb.worksheets): raise ValueError("원본 시트 없음")
            ws=wb.worksheets[a.sheet-1];merges=m.merged_lookup(ws)
            h,mp=m.detect_header(ws,merges,a.header_row,a.iteration_column)
            for i in range(h+1,ws.max_row+1):
                table=m.read_cell(ws,i,mp["Table"],merges)
                system=m.read_cell(ws,i,mp["Schema"],merges)
                if not in_scope(table,system): continue
                if all(m.blank(ws.cell(i,j).value) for j in mp.values()): continue
                vals={f:m.read_cell(ws,i,j,merges) for f,j in mp.items()}
                rec={**vals,"원본파일":path.name,"원본경로":str(path),"원본시트":ws.title,"원본행":i}
                if fw is None: fw=load_workbook(path,data_only=False)
                fws=fw.worksheets[a.sheet-1]
                original_iter=m.read_cell(fws,i,mp["Iteration"],merges)
                if not m.iter_one(vals["Iteration"]): status="Iteration 1 필터 제외"
                elif any(m.blank(vals[k]) for k in m.KEYS): status="식별키 공란 오류"
                else:
                    status="취합 입력"
                    file_valid.append(rec)
                fills=[f"{ws.cell(i,j).coordinate}={fill_text(ws.cell(i,j))}" for j in range(mp["Table"],max(mp.values())+1) if fill_text(ws.cell(i,j))]
                file_raw.append({**rec,"원본 필터 결과":status,
                    "Iteration 실제 Python 값":safe_repr(vals["Iteration"]),
                    "Iteration 원본 입력/수식":safe_repr(original_iter),
                    "Iteration 수식 셀": "Y" if isinstance(original_iter,str) and original_iter.startswith("=") else "N",
                    "Table 배경":fill_text(ws.cell(i,mp["Table"])),
                    "Table 이후 직접 채우기":", ".join(fills),
                    "현재 취합 행":", ".join(map(str,actual.get(key(rec),[])))})
            raw.extend(file_raw);valid.extend(file_valid)
            files.append({"원본파일":path.name,"처리":"정상","헤더행":h,"발견행":len(file_raw),"취합 입력행":len(file_valid)})
            print(f"{path.name}: 발견 {len(file_raw)} / 취합입력 {len(file_valid)}",flush=True)
        except Exception as e:
            files.append({"원본파일":path.name,"처리":"실패","오류":str(e)})
            print(f"{path.name}: 실패 {e}",flush=True)
        finally:
            if fw: fw.close()
            if wb: wb.close()
    clean,conflicts,dups,provenance,*_=m.merge_records(valid,a.case_sensitive)
    expected={key(r) for r in clean}
    proven={(r["원본파일"],r["원본시트"],r["원본행"],key(r)):r for r in provenance}
    def marker(r): return (r["원본파일"],r["원본시트"],r["원본행"],key(r))
    for r in raw:
        p=proven.get(marker(r),{})
        r["재현 처리상태"]=p.get("처리상태","")
        r["재현 처리사유"]=p.get("처리사유","")
        r["미확정컬럼"]=p.get("미확정컬럼","")
        k=key(r)
        r["현재 취합 여부"]="Y" if k in actual else "N"
        r["진단"]=("현재 취합에 존재" if k in actual else
                  r["원본 필터 결과"] if r["원본 필터 결과"]!="취합 입력" else
                  "현재 코드상 취합되어야 하나 실제 취합본에 없음" if k in expected else
                  "현재 코드 재현 결과 미확정/충돌")
    counts=Counter(r["진단"] for r in raw)
    stats=[("검색 테이블",a.table),("검색 시스템",a.system or "전체"),
           ("원본 파일 수",len(paths)),("원본 읽기 실패 파일 수",sum(r["처리"]=="실패" for r in files)),
           ("원본 발견 행수",len(raw)),("현재 코드 취합 입력행",len(valid)),
           ("현재 코드 재현 취합 고유컬럼",len(expected)),("현재 취합 고유컬럼",len(actual)),
           ("현재 코드상 취합되나 실제 누락 고유컬럼",len(expected-set(actual))),
           ("현재 취합에만 존재 고유컬럼",len(set(actual)-expected))]
    stats.extend(sorted(counts.items()))
    stats.append(("주의","현재 코드/현재 원본으로 재현. 과거 실행 당시 파일과 버전 차이는 확정할 수 없음. 배경색은 직접 지정된 fill만 기록."))
    if not raw: stats.append(("추가 확인","원본에서 읽힌 테이블명으로 일치하는 행이 없음. 원본 파일/시트/테이블명/수식 캐시 확인."))
    book=Workbook();book.remove(book.active)
    m.write_sheet(book,"01_진단요약",["항목","값"],[{"항목":k,"값":v} for k,v in stats])
    extra=["원본파일","원본시트","원본행","원본 필터 결과","Iteration 실제 Python 값","Iteration 원본 입력/수식","Iteration 수식 셀","Table 배경","Table 이후 직접 채우기","재현 처리상태","재현 처리사유","미확정컬럼","현재 취합 여부","현재 취합 행","진단"]
    m.write_sheet(book,"02_원본행진단",m.FIELDS+extra,raw)
    m.write_sheet(book,"03_현재취합",["취합 행"]+m.FIELDS,actual_rows)
    m.write_sheet(book,"04_원본파일통계",["원본파일","처리","헤더행","발견행","취합 입력행","오류"],files)
    if a.output.resolve() in paths+[a.merged.resolve()]: raise ValueError("입력 덮어쓰기 금지")
    created=False
    try:
        with a.output.open("xb") as fp: created=True;book.save(fp)
        check=load_workbook(a.output,read_only=True);check.close()
    except Exception:
        if created:a.output.unlink(missing_ok=True)
        raise
    finally: book.close()
    for k,v in stats: print(f"{k}: {v}")
    print(f"저장: {a.output}")
if __name__=="__main__": main()
