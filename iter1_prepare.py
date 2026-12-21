# One command: reviewed merge -> exclude -> 7-column Flow 1 input.
# Optional --raw: merge a folder of original files first. Stops on unresolved rows.
import argparse, subprocess, sys, tempfile
from pathlib import Path
from openpyxl import Workbook, load_workbook
HERE=Path(__file__).resolve().parent
HEADERS=["No","시스템","테이블","컬럼","Column 설명","데이터값","고유값 개수"]
def run(args):
    subprocess.run([sys.executable,*map(str,args)],check=True)
def main():
    ap=argparse.ArgumentParser()
    ap.add_argument("source",type=Path,help="Reviewed merged workbook or raw folder with --raw")
    ap.add_argument("exclusion",type=Path)
    ap.add_argument("--raw",action="store_true")
    ap.add_argument("--output-dir",type=Path,default=Path("ITER1_prepared"))
    ap.add_argument("--reviewed",action="store_true",help="Confirm that all unresolved rows were reviewed and added to merge result if needed")
    ap.add_argument("--erp-as-sap",action="store_true")
    ap.add_argument("--exclude-header-row",type=int)
    a=ap.parse_args()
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
    # 기존 제외 코드는 임시 폴더에서만 실행, 최종 파일은 한 개만 생성.
    with tempfile.TemporaryDirectory(dir=out) as td:
        filtered=Path(td)/"filtered.xlsx";audit=Path(td)/"audit.xlsx"
        cmd=[HERE/"2026-12-21_exclude_tables.py",src,a.exclusion,"--sheet",str(source_index),"--output",filtered,"--audit",audit]
        if a.erp_as_sap: cmd.append("--erp-as-sap")
        if a.exclude_header_row: cmd.extend(["--exclude-header-row",a.exclude_header_row])
        run(cmd)
        aw=load_workbook(audit,read_only=True,data_only=True)
        wb=load_workbook(filtered,read_only=True,data_only=True)
        dst=Workbook();ws=dst.active
        blocked=False
        try:
            decision_rows=list(aw["06_관리목록판정"].values)
            blocked=any(r[4] in ("검토 필요","미기입") for r in decision_rows[1:]) or aw["07_관리목록키오류"].max_row>1 or aw["04_키오류"].max_row>1
            def append_safe(sheet, values):
                sheet.append(list(values))
                for cell in sheet[sheet.max_row]:
                    if isinstance(cell.value,str): cell.data_type="s"
            def copy_sheet(source, title=None):
                dest=dst.create_sheet(title or source.title)
                for row in source.values: append_safe(dest,row)
                dest.freeze_panes="A2";dest.auto_filter.ref=dest.dimensions
            if blocked:
                ws.title="검토중단"
                ws.append(["제외 목록 또는 입력 키오류 검토 필요. Flow 1 실행 금지."])
            else:
                ws.title="조회대상";ws.append(HEADERS)
                rows=iter(wb[source_sheet].values);h=list(next(rows));ix=[h.index(k) for k in ("Schema","Table","Column","Column 설명")]
                seen=set()
                for row in rows:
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
    print(f"Ready: {target} / {len(seen)} columns")
if __name__=="__main__": main()
