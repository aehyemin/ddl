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
        merged=out/"ITER1_취합.xlsx"
        run([HERE/"2026-12-21_iter1_merge.py",src,"--output",merged])
        src=merged
    wb=load_workbook(src,read_only=True,data_only=True)
    try:
        if "02_취합결과" not in wb.sheetnames: raise ValueError("02_취합결과 missing")
        summary=dict((r[0],r[1]) for r in wb["01_취합요약"].values if len(r)>=2) if "01_취합요약" in wb.sheetnames else {}
        if (int(summary.get("작성값 미확정 후보",0)) or int(summary.get("식별키 오류 행",0))) and not a.reviewed:
            raise ValueError("Merge has unresolved/key errors. Review and complete 02_취합결과, then rerun without --raw and with --reviewed.")
    finally: wb.close()
    target=out/"ITER1_조회대상.xlsx"
    audit=out/"ITER1_수집제외내역.xlsx"
    filtered=out/"ITER1_수집대상.xlsx"
    if any(p.exists() for p in (target,audit,filtered)): raise FileExistsError("Use a new --output-dir")
    cmd=[HERE/"2026-12-21_exclude_tables.py",src,a.exclusion,"--sheet","02_취합결과","--output",filtered,"--audit",audit]
    if a.erp_as_sap: cmd.append("--erp-as-sap")
    if a.exclude_header_row: cmd.extend(["--exclude-header-row",a.exclude_header_row])
    run(cmd)
    # Stop on ambiguous/invalid management rows, never silently call DB for them.
    aw=load_workbook(audit,read_only=True,data_only=True)
    try:
        decision_rows=list(aw["06_관리목록판정"].values)
        if any(r[4] in ("검토 필요","미기입") for r in decision_rows[1:]) or aw["07_관리목록키오류"].max_row>1:
            raise ValueError("Exclusion list needs review; inspect audit before DB query")
    finally: aw.close()
    wb=load_workbook(filtered,read_only=True,data_only=True)
    dst=Workbook();ws=dst.active;ws.title="조회대상";ws.append(HEADERS)
    try:
        rows=iter(wb["02_취합결과"].values);h=list(next(rows));ix=[h.index(k) for k in ("Schema","Table","Column","Column 설명")]
        seen=set()
        for row in rows:
            values=[str(row[i]).strip() if row[i] is not None else "" for i in ix]
            key=tuple(v.casefold() for v in values[:3])
            if not all(key) or key in seen: raise ValueError("Blank/duplicate source key")
            seen.add(key)
            ws.append([len(seen),*values,"",""])
            for cell in ws[ws.max_row]:
                if isinstance(cell.value,str): cell.data_type="s"
        if not seen: raise ValueError("No target columns")
        ws.freeze_panes="A2";ws.auto_filter.ref=ws.dimensions
        with target.open("xb") as fp: dst.save(fp)
        print(f"Ready: {target} / {len(seen)} columns")
    finally: wb.close();dst.close()
if __name__=="__main__": main()
