# 2026-12-16: DB Profiler JSONL 체크포인트 -> db_profiled.xlsx.
# 사용: python 2026-12-21_iter1_profile_to_excel.py "실행폴더"
# 필요: openpyxl. DB/LLM 연결 없음. 조회가 완료된 폴더만 변환.
# 1 LLM 판별 대상, 2 LLM 판별 비대상, 3 미존재 및 조회 실패. No는 원본 유지.
# 결과는 폐쇄망의 승인된 경로에만 보관. 입력 및 기존 출력 덮어쓰기 금지.
import argparse
import hashlib
import json
import os
import time
from pathlib import Path
from uuid import uuid4
from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell

LIMIT = 1048575
LONG_VALUE_LENGTH = 10_000
LONG_REASON = f"VALUE_LENGTH_GTE_{LONG_VALUE_LENGTH}"
VALUE_HEADERS = ["No", "데이터값", "빈도", "SQL NULL"]
NULL_HEADERS = ["DB 문자열 NULL 개수", "DB 유효 데이터 개수", "DB 통합 NULL 비율", "판별 대상 여부", "자동 제외 사유"]
AUTO_REASON = "샘플 기준 SQL NULL 또는 문자열 NULL 100%"

def iter1_exception(row):
    if row.get("DB 조회 상태") != "FAILED":
        return ""
    def compact(v):
        return "".join(str(v).upper().split())
    system = compact(row.get("시스템"))
    table = str(row.get("테이블", "")).strip().rsplit(".", 1)[-1].upper()
    column = str(row.get("컬럼", "")).strip().upper()
    err = compact(row.get("DB 조회 오류"))
    if err not in ("OPERATIONALERRORSQLSTATE=HYT00", "OPERATIONALERRORSQLSTATEHYT00", "HYT00"):
        return ""
    if system in ("LAS", "LAS(법무)", "LAS(법무시스템)"):
        if table == "FILES" and column == "DOCUMENTSTRING":
            return "LAS Files.DocumentString 파일 데이터"
        if table == "SIGNEDCONTRACT" or column == "SIGNEDCONTRACT":
            return "LAS SignedContract 문서 데이터"
    if system in ("SFDC", "CRM") and table == "CONTENTVERSION" and column == "VERSIONDATA":
        return "SFDC ContentVersion.VersionData 파일 데이터"
    return ""


def review_reason(error):
    code = str(error or "").strip().upper()
    if code.startswith("COLUMN_NOT_FOUND"):
        return "컬럼 미존재 또는 조회 권한 확인 필요"
    if code.startswith("TABLE_NOT_FOUND"):
        return "테이블 미존재 또는 조회 권한 확인 필요"
    if "HYT00" in code:
        return "조회 시간 초과"
    return "기타 DB 조회 실패"


def null_profile(p, groups):
    result = dict.fromkeys(NULL_HEADERS, "")
    result["판별 대상 여부"] = "Y"
    reason = iter1_exception(p)
    if reason:
        result.update({"판별 대상 여부": "N", "자동 제외 사유": reason})
        return result
    if p["DB 조회 상태"] == "FAILED" and p.get("DB 조회 오류") == "VALUE_TOO_LONG":
        result.update({"판별 대상 여부": "N", "자동 제외 사유": "VALUE_TOO_LONG"})
        return result
    if p["DB 조회 상태"] != "SUCCESS":
        return result
    count = int(p["DB 표본 행수"])
    sql_null = sum(int(v["빈도"]) for v in groups if v["SQL NULL"] == "Y")
    if sql_null != int(p["DB NULL 개수"]):
        raise ValueError("Checkpoint SQL NULL count mismatch")
    string_null = sum(int(v["빈도"]) for v in groups
                      if v["SQL NULL"] == "N" and isinstance(v["데이터값"], str)
                      and v["데이터값"].strip().casefold() == "null")
    valid = count - sql_null - string_null
    if valid < 0:
        raise ValueError("Invalid NULL count")
    result.update({"DB 문자열 NULL 개수": string_null, "DB 유효 데이터 개수": valid,
                   "DB 통합 NULL 비율": (sql_null + string_null)/count if count else ""})
    if count > 0 and valid == 0:
        result.update({"판별 대상 여부": "N", "자동 제외 사유": AUTO_REASON})
    elif any(v["SQL NULL"] == "N" and len(v["데이터값"]) >= LONG_VALUE_LENGTH
             and v["데이터값"].strip().casefold() != "null" for v in groups):
        result.update({"판별 대상 여부": "N", "자동 제외 사유": LONG_REASON})
    return result

def append_safe(ws, values):
    cells = []
    for v in values:
        if isinstance(v, str):
            if len(v) > 32767:
                raise ValueError("Excel cell length exceeded")
            c = WriteOnlyCell(ws, value=v)
            c.data_type = "s"
            cells.append(c)
        else:
            cells.append(v)
    ws.append(cells)

def records(path):
    with path.open("rb") as f:
        for i, line in enumerate(f, 1):
            if not line.endswith(b"\n"):
                raise ValueError("Incomplete checkpoint line; resume Flow 1 first")
            obj = json.loads(line)
            if obj["ordinal"] != i:
                raise ValueError("Invalid checkpoint ordinal")
            yield obj

def convert(folder, output):
    manifest = json.loads((folder/"manifest.json").read_text(encoding="utf-8"))
    expected = int(manifest["candidate_count"])
    if expected < 1:
        raise ValueError("No candidates")
    if output.exists():
        raise FileExistsError("Output exists; use --output with a new name")
    if output.resolve() in {(folder/x).resolve() for x in ("profiles.jsonl","manifest.json","excluded.json","progress.log")}:
        raise ValueError("Output must not replace checkpoint files")
    # 먼저 완료 상태 확인. 부분 조회 결과로 최종 엑셀 생성 금지.
    count = signed_count = 0
    for obj in records(folder/"profiles.jsonl"):
        count += 1
        if iter1_exception(obj["profile"]) == "LAS SignedContract 문서 데이터":
            signed_count += 1
    if count != expected:
        raise ValueError(f"Checkpoint incomplete: {count}/{expected}. Resume Flow 1.")
    excluded = json.loads((folder/"excluded.json").read_text(encoding="utf-8"))
    if len(excluded) != manifest["excluded_count"]:
        raise ValueError("Excluded count mismatch")
    if manifest.get("schema_policy") != "iter1_v1":
        raise ValueError("ITER1 checkpoint required")
    if excluded:
        raise ValueError("Blank source keys in excluded.json; review and rerun preparation")
    started = time.monotonic()
    wb = Workbook(write_only=True)
    pws = wb.create_sheet("LLM 판별 대상")
    nws = wb.create_sheet("LLM 판별 비대상")
    mws = wb.create_sheet("미존재 및 조회 실패")
    pws.freeze_panes = nws.freeze_panes = mws.freeze_panes = "A2"
    basic = ["No","시스템","테이블","컬럼","Column 설명","데이터값","고유값 개수"]
    missing_headers = basic[:5] + ["제외 사유", "DB 조회 오류"]
    append_safe(mws, missing_headers)
    missing = llm_candidates = length_excluded = 0
    for sheet, widths in ((nws,[10,22,32,32,42,50,16]),(pws,[10,22,32,32,42,50,16]),(mws,[10,22,32,32,42,30,44])):
        for letter, width in zip("ABCDEFG", widths):
            sheet.column_dimensions[letter].width = width
    pheaders = None
    success = auto_excluded = vcount = exceptions = unresolved = 0
    for i, obj in enumerate(records(folder/"profiles.jsonl"), 1):
        p = dict(obj["profile"])
        groups = obj["values"]
        if any(str(v["No"]) != str(p["No"]) for v in groups):
            raise ValueError("Checkpoint No mismatch")
        if p["DB 조회 상태"] not in ("SUCCESS","FAILED"):
            raise ValueError(f"Unknown DB status at ordinal {i}")
        p.update(null_profile(p,groups))
        if signed_count > 1 and p["자동 제외 사유"] == "LAS SignedContract 문서 데이터":
            p.update({"판별 대상 여부":"Y","자동 제외 사유":""})
            print("SignedContract HYT00 여러 건: 자동 N 보류, 확인 필요 No",p["No"])
        length_excluded += p["자동 제외 사유"] == LONG_REASON
        exceptions += bool(iter1_exception(p) and p["판별 대상 여부"] == "N")
        auto_excluded += p["판별 대상 여부"] == "N"
        if p["DB 조회 상태"] == "SUCCESS":
            success += 1
            if (sum(v["SQL NULL"]=="N" for v in groups) != p["DB 고유값 개수"]
                or sum(int(v["빈도"]) for v in groups) != p["DB 표본 행수"]):
                raise ValueError("Checkpoint value count mismatch")
            valid = [v["데이터값"] for v in groups if v["SQL NULL"]=="N" and v["데이터값"].strip().casefold()!="null"]
            p["고유값 개수"] = len(valid)
            display = json.dumps(valid,ensure_ascii=False)
            if len(display)>32000:
                display=display[:31950]+" ... (표시 생략; 원본 체크포인트 보존)"
            p["데이터값"] = display if valid else ("NULL" if p["DB 표본 행수"] else "[]")
        elif groups:
            raise ValueError("Failed profile unexpectedly contains values")
        # Workbook과 원래 조회 실행을 정확히 연결. 판별 모델에는 전달하지 않음.
        p["DB 레코드 SHA256"] = hashlib.sha256(json.dumps(obj,ensure_ascii=False,sort_keys=True,separators=(",",":")).encode("utf-8")).hexdigest()
        if pheaders is None:
            pheaders = basic + [h for h in p if h not in basic]
            append_safe(pws,pheaders)
            append_safe(nws,pheaders)
        if set(p) != set(pheaders):
            raise ValueError("Profile header mismatch")
        if p["DB 조회 상태"] == "FAILED" and p["판별 대상 여부"] != "N":
            error = p.get("DB 조회 오류", "")
            append_safe(mws, [p[h] for h in basic[:5]] + [review_reason(error), error])
            missing += 1
        elif p["판별 대상 여부"] == "N":
            append_safe(nws,[p[h] for h in pheaders])
        else:
            llm_candidates += 1
            unresolved += p["DB 조회 상태"] == "FAILED" and p["판별 대상 여부"] == "Y"
            append_safe(pws,[p[h] for h in pheaders])
        vcount += len(groups)
        if i % 200 == 0 or i == expected:
            print(f"Excel rows: candidates {i}/{expected}, values {vcount}",flush=True)
    if missing + auto_excluded + llm_candidates != expected or unresolved:
        raise ValueError("Profile counts inconsistent")
    mws.auto_filter.ref = f"A1:G{missing+1}"
    last = __import__("openpyxl").utils.get_column_letter(len(pheaders))
    pws.auto_filter.ref = f"A1:{last}{llm_candidates+1}"
    nws.auto_filter.ref = f"A1:{last}{auto_excluded+1}"
    output.parent.mkdir(parents=True,exist_ok=True)
    temp=output.with_name(output.stem+"_"+uuid4().hex[:8]+".tmp.xlsx")
    try:
        print("Saving workbook...",flush=True)
        wb.save(temp)
        # Windows rename은 기존 파일을 덮어쓰지 않는다. 다른 환경도 사전 확인.
        if output.exists():
            raise FileExistsError("Output already exists")
        temp.rename(output)
    finally:
        if temp.exists():
            temp.unlink()
    print(f"Saved: {output} / cleaned={expected-missing} missing_columns={missing} success={success} failed={expected-success} auto_excluded={auto_excluded} length_excluded={length_excluded} exceptions={exceptions} unresolved={unresolved} llm_candidates={llm_candidates} values={vcount} / {time.monotonic()-started:.1f}s",flush=True)

def main():
    parser=argparse.ArgumentParser()
    parser.add_argument("run_folder",type=Path)
    parser.add_argument("--output",type=Path)
    args=parser.parse_args()
    folder=args.run_folder.resolve()
    convert(folder,args.output.resolve() if args.output else folder/"03_ITER1_DB_Profiled.xlsx")

if __name__=="__main__":
    main()
