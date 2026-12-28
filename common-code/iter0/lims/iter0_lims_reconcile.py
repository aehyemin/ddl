"""보정 완료된 Iter0 Flow1 결과에서 LIMS 공통 키를 LIMS2 기준으로 한 번만 채택.
LIMS1 전용은 기존 값과 No를 보존하고 LIMS로 표시. 원본 파일 변경 없음. Python 3.9+, openpyxl.
"""
import argparse
import subprocess
import sys
import hashlib
import json
from pathlib import Path
from tempfile import TemporaryDirectory
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

HEAD=["No","시스템","테이블","컬럼","Column 설명","데이터값","고유값 개수"]


def encode(obj):
    return json.dumps(obj,ensure_ascii=False,allow_nan=False,separators=(",",":"))


def fingerprint(rows,n):
    source=[{k:r["profile"][k] for k in HEAD} for r in rows]
    return hashlib.sha256(encode(dict(source=source,excluded=[],sample_size=n)).encode()).hexdigest()


def key(p):
    return tuple(str(p[k]).strip().casefold() for k in HEAD[2:4])


def load(folder):
    m=json.loads((folder/"manifest.json").read_text(encoding="utf-8"))
    if (m.get("iter0_mapping")!=2 or m["source_headers"]!=HEAD or not m.get("db_identity")
        or m["excluded_count"] or json.loads((folder/"excluded.json").read_text(encoding="utf-8"))):
        raise ValueError("Iter0 분리 조회 결과 폴더를 확인하세요.")
    rows=[]
    keys=set()
    ids=set()
    with (folder/"profiles.jsonl").open("rb") as fp:
        for i,line in enumerate(fp,1):
            obj=json.loads(line)
            p=obj["profile"]
            no=str(p["No"]).strip()
            k=(p["시스템"],*key(p))
            if (not line.endswith(b"\n") or obj["ordinal"]!=i or no in ids or not no or k in keys
                or p["DB 조회 상태"] not in ("SUCCESS","FAILED")
                or any(str(v["No"]).strip()!=no for v in obj["values"])):
                raise ValueError(f"조회 결과 오류 또는 중복: {i}행")
            ids.add(no)
            keys.add(k)
            rows.append(obj)
    if not rows or len(rows)!=m["candidate_count"] or fingerprint(rows,m["sample_size"])!=m["fingerprint"]:
        raise ValueError("체크포인트 건수 또는 입력 정보 불일치")
    return m,rows


def sheet(wb,title,head,rows):
    ws=wb.create_sheet(title)
    ws.append(head)
    for c in ws[1]:
        c.font=Font(bold=True,color="FFFFFF")
        c.fill=PatternFill("solid",fgColor="24476A")
        ws.column_dimensions[c.column_letter].width=28
    for i,row in enumerate(rows,2):
        for j,value in enumerate(row,1):
            cell=ws.cell(i,j,value)
            if isinstance(value,str):
                cell.data_type="s"
    ws.freeze_panes="A2"
    ws.auto_filter.ref=ws.dimensions


def run(a,work):
    m,rows=load(a.source)
    if m.get("lims_source"):
        raise ValueError("이미 처리된 결과입니다.")
    if len(rows)!=5052:
        raise ValueError("신규 5건을 제외한 보정 완료 result 폴더(5052건)를 지정하세요.")
    v1={key(r["profile"]):r for r in rows if r["profile"]["시스템"]=="LIMS1"}
    v2={key(r["profile"]):r for r in rows if r["profile"]["시스템"]=="LIMS2"}
    if not v1 or not v2:
        raise ValueError("LIMS1과 LIMS2 분리 조회 결과가 모두 필요합니다.")
    common=v1.keys() & v2.keys()
    only=v1.keys()-v2.keys()
    print(f"입력 {len(rows)} / 공통 {len(common)} / LIMS1 전용 {len(only)} / LIMS2 전용 {len(v2)-len(common)}")
    def is_first(r):
        return r["profile"]["시스템"]=="LIMS1"
    kept=[r for r in rows if not is_first(r) or key(r["profile"]) in only]
    def digest(r):
        data=json.dumps(r,ensure_ascii=False,sort_keys=True,separators=(",",":"))
        return hashlib.sha256(data.encode()).hexdigest()
    original={str(r["profile"]["No"]).strip():(tuple(str(r["profile"][k]).strip() for k in HEAD[1:4]),digest(r)) for r in rows}
    for k in only:
        v1[k]["profile"]["시스템"]="LIMS"
    def fields(r):
        return [r["profile"][h] for h in HEAD]
    wb=Workbook()
    wb.remove(wb.active)
    sheet(wb,"조회대상",HEAD,(fields(r) for r in kept))
    sheet(wb,"공통_LIMS2채택",["LIMS1 No","LIMS2 No","테이블","컬럼","LIMS1 설명","LIMS2 설명"],
          ([fields(v1[k])[0],fields(v2[k])[0],*fields(v2[k])[2:4],fields(v1[k])[4],fields(v2[k])[4]] for k in sorted(common)))
    sheet(wb,"LIMS1전용",HEAD,(fields(v1[k]) for k in sorted(only)))
    wb.save(work/"01_ITER0_조회대상.xlsx")
    print("중복 제거 후",len(kept))
    for i,r in enumerate(kept,1):
        r["ordinal"]=i
    m.update(candidate_count=len(kept),fingerprint=fingerprint(kept,m["sample_size"]),lims_source="prefer_v2_keep_v1_only")
    dest=work/"result"
    dest.mkdir()
    (dest/"manifest.json").write_text(encode(m),encoding="utf-8")
    (dest/"excluded.json").write_text("[]",encoding="utf-8")
    with (dest/"profiles.jsonl").open("wb") as fp:
        for r in kept:
            fp.write((encode(r)+"\n").encode())
    load(dest)
    profile=work/"02_ITER0_DB_Profiled.xlsx"
    converter=Path(__file__).resolve().parents[3]/"common-code/iter1/profiling/iter1_profile_to_excel.py"
    subprocess.run([sys.executable,str(converter),str(dest), "--output",str(profile)],check=True)
    if a.trials:
        book=load_workbook(profile,read_only=True,data_only=True)
        it=book.worksheets[0].values
        names=list(next(it))
        candidates={str(row[0]).strip():dict(zip(names,row)) for row in it}
        book.close()
        inp=load_workbook(a.trials,read_only=True,data_only=True)
        out=Workbook()
        out.remove(out.active)
        trials=["Trial_1","Trial_2","Trial_3"]
        if not set(trials).issubset(inp.sheetnames):
            raise ValueError("기존 Flow2 완료 결과의 Trial_1~3을 확인하세요.")
        for ws in inp.worksheets:
            it=ws.values
            head=list(next(it))
            indices={h:head.index(h) for h in HEAD[:4]}
            def filtered():
                seen=set()
                for row in it:
                    if not any(x is not None for x in row):
                        continue
                    no=str(row[indices["No"]]).strip()
                    ident=tuple(str(row[indices[k]]).strip() for k in HEAD[1:4])
                    if no not in original or original[no][0]!=ident:
                        raise ValueError(f"{ws.title} 원본 키 불일치 No {no}")
                    if "DB 레코드 SHA256" in head and row[head.index("DB 레코드 SHA256")]!=original[no][1]:
                        raise ValueError(f"{ws.title} 원본 조회 결과 불일치 No {no}")
                    if no not in candidates:
                        continue
                    if ws.title in trials and no in seen:
                        raise ValueError(f"{ws.title} No 중복 {no}")
                    seen.add(no)
                    yield [candidates[no].get(h,v) for h,v in zip(head,row)]
                if ws.title in trials and seen!=set(candidates):
                    raise ValueError(f"{ws.title} 미완료 또는 누락 {len(set(candidates)-seen)}건. 기존 결과 파일을 확인하세요.")
            sheet(out,ws.title,head,filtered())
        inp.close()
        out.save(work/"03_ITER0_판별결과.xlsx")
        print("기존 판별 결과 유지",len(candidates),"개 × 3회")
        report=Path(__file__).resolve().parents[3]/"common-code/iter0/reporting/iter0_report.py"
        subprocess.run([sys.executable,str(report),str(profile),str(work/"03_ITER0_판별결과.xlsx"),
                        "--checkpoint-dir",str(dest),"--output",str(work/"04_ITER0_판별보고서.xlsx"),
                        "--codes-output",str(work/"05_ITER0_공통코드_정의후보.xlsx")],check=True)
    print("기존 LIMS1 전용은 LIMS로 표시합니다. 추가 DB/LLM 호출 없음.")
    print("최종 대상",len(kept),"조회 실패",sum(r["profile"]["DB 조회 상태"]=="FAILED" for r in kept))


if __name__=="__main__":
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source",type=Path)
    parser.add_argument("--output",required=True,type=Path)
    parser.add_argument("--trials",type=Path,help="기존 Flow2 완료 엑셀. 생략 시 02까지만 생성")
    args=parser.parse_args()
    if args.output.exists():
        parser.error("새 출력 폴더를 지정하세요.")
    args.output.parent.mkdir(parents=True,exist_ok=True)
    with TemporaryDirectory(dir=args.output.parent) as d:
        work=Path(d)/"new"
        work.mkdir()
        run(args,work)
        work.rename(args.output)
    print(args.output.resolve())
