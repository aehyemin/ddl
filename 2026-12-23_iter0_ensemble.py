"""Iter0 Flow2: 3 independent Runner journals -> 03 model comparison workbook.
Python 3.9+, pandas, openpyxl. No model calls. Use the same 02 input, instructions and batch size.
python 2026-12-23_iter0_ensemble.py "02_ITER0_DB_Profiled.xlsx" "nemotron" "glm" "qwen"
Each path must point to one responses.jsonl or a directory containing exactly one.
Use Trial 1 of each model. Confirm the model tags and prompt in Langflow before running.
"""
import argparse
import json
from pathlib import Path
from collections import Counter
from uuid import uuid4
import pandas as pd
from openpyxl import load_workbook

MODELS=["Nemotron","GLM 5.3 NVFP4","Qwen 3.5 397B"]

def validate_response(body, inputs):
    text = body.strip()
    if text.startswith("```") and text.endswith("```") and "\n" in text:
        text = text.split("\n", 1)[1][:-3].strip()
    rows = json.loads(text)
    if not isinstance(rows, list) or len(rows) != len(inputs):
        raise ValueError("Incorrect row count")
    remaining = {str(r["No"]).strip() for r in inputs}
    for row in rows:
        if not isinstance(row, dict) or set(row) != {"No", "공통코드 여부", "판별근거"}:
            raise ValueError("Invalid fields")
        key = str(row["No"]).strip()
        if type(row["No"]) not in (int, float, str) or key not in remaining:
            raise ValueError("Unexpected or duplicate No")
        remaining.remove(key)
        if (not isinstance(row["공통코드 여부"], str) or row["공통코드 여부"].strip() not in ("Y", "N", "보류")
                or not isinstance(row["판별근거"], str) or not row["판별근거"].strip()):
            raise ValueError("Invalid classification or reason")


HEADERS = [
    "No", "시스템", "테이블", "컬럼", "Column 설명",
    "데이터값", "고유값 개수",
    "DB 조회 상태", "DB 데이터 타입", "DB 데이터 길이", "DB 표본 행수", "DB 고유값 개수",
    "DB NULL 개수", "DB NULL 비율", "DB 고유값 비율", "DB 상위값 JSON",
    "DB 생략 고유값 개수", "DB 조회 오류", "DB 조회 시간(ms)", "DB 문자열 NULL 개수", "DB 유효 데이터 개수", "DB 통합 NULL 비율", "판별 대상 여부", "자동 제외 사유", "DB 레코드 SHA256"
]

def normalize(value):
    return "".join(str(value).replace("\ufeff", "").replace("\u200b", "").split()).casefold()

def model_record(record):
    # Flow 2 원본은 수정하지 않는다. 상위값의 완전성을 확인할 때만 중복을 제거한다.
    item = record.copy()
    if item.pop("DB 조회 상태") != "SUCCESS":
        raise ValueError("LLM 입력에 조회 실패 행이 있습니다.")
    display = str(item["데이터값"] or "")
    item["데이터값"] = display[:2000]
    try:
        raw = item["DB 상위값 JSON"]
        top = json.loads(raw) if isinstance(raw, str) else raw
        if not isinstance(top, list) or not all(
            isinstance(v, dict) and isinstance(v.get("value"), str)
            and type(v.get("truncated")) is bool and type(v.get("frequency")) is int
            and v["frequency"] > 0 for v in top
        ):
            return item
        item["DB 상위값 JSON"] = top
        if not top or any(v["truncated"] for v in top) or int(item["DB 생략 고유값 개수"]) != 0:
            return item
        values = json.loads(display)
        covered = {v["value"] for v in top if v["value"].strip().casefold() != "null"}
        if (isinstance(values, list) and values and len(values) == len(covered)
                and len(values) == int(item["고유값 개수"]) and set(values) == covered):
            del item["데이터값"]
    except (ValueError, TypeError, KeyError):
        # 표시값이 엑셀에서 잘렸거나 원본 형식이 불명확하면 기존 표시값을 유지한다.
        pass
    return item


def read_source(path,max_rows=0):
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        if wb.sheetnames[:3] != ["LLM 판별 대상","LLM 판별 비대상","미존재 및 조회 실패"]:
            raise ValueError("3시트 형식의 02 파일을 선택하세요.")
        rows = wb.worksheets[0].iter_rows(values_only=True)
        headers = list(next(rows))
        if not set(HEADERS).issubset(headers) or len(set(headers)) != len(headers):
            raise ValueError("02 헤더 확인 필요")
        records = [dict(zip(headers, ("" if v is None else v for v in row))) for row in rows if any(v is not None for v in row)]
    finally:
        wb.close()
    if max_rows:
        if len(records)<max_rows:
            raise ValueError("Max Rows가 02 판별 대상 수보다 큽니다.")
        records=records[:max_rows]
    if not records or any(r["판별 대상 여부"]!="Y" or r["DB 조회 상태"]!="SUCCESS" for r in records):
        raise ValueError("LLM 판별 대상 시트를 확인하세요.")
    ids = [str(r["No"]).strip() for r in records]
    if len(set(ids)) != len(ids) or "" in ids:
        raise ValueError("02 No 중복 또는 공란")
    # Mirror the reader and builder JSON round trips, including numeric precision.
    data = json.loads(pd.DataFrame(records, dtype=object).to_json(orient="records", force_ascii=False, date_format="iso"))
    data = json.loads(pd.DataFrame(data).to_json(orient="records", force_ascii=False))
    fields = HEADERS[:17] + ["DB 유효 데이터 개수", "DB 문자열 NULL 개수"]
    return headers, records, [model_record({k:r[k] for k in fields}) for r in data]



def journal(p):
    files=list(p.rglob("responses.jsonl")) if p.is_dir() else [p]
    if len(files)!=1 or not files[0].is_file() or files[0].name!="responses.jsonl":
        raise ValueError(f"{p}: responses.jsonl 파일 한 개를 지정하세요.")
    return files[0].resolve()


def read_model(path,items,size,number):
    count=(len(items)+size-1)//size
    batches={}
    with path.open("rb") as fp:
        for ln,raw in enumerate(fp,1):
            if not raw.endswith(b"\n"):
                raise ValueError(f"{path}: 기록 중인 파일입니다.")
            r=json.loads(raw)
            i=r["batch_index"]
            if type(i) is not int or i<0 or r["trial"]!=1+i//count:
                raise ValueError(f"{path}: 배치 순서 오류 {ln}")
            if r["trial"]!=1:
                continue
            expected=items[i*size:(i+1)*size]
            if (r["batch"]!=i+1 or r["mode"]!="LLM" or r["row_count"]!=len(expected)
                    or json.loads(r["data"])!=expected):
                raise ValueError(f"{path}: 02 입력 또는 Batch Size 불일치 {i+1}")
            if i in batches and not batches[i]["runner_error"]:
                raise ValueError(f"{path}: 중복 배치 {i+1}")
            if not isinstance(r["runner_error"],str):
                raise ValueError("Invalid error field")
            if not r["runner_error"]:
                validate_response(r["model_response"],expected)
            batches[i]=r
    failed=[i+1 for i in range(count) if i not in batches or batches[i]["runner_error"]]
    if failed:
        raise ValueError(f"{MODELS[number-1]} 실패 또는 미완료 배치 {len(failed)}개: {failed[:20]}. 동일 설정으로 해당 Runner를 재개하세요.")
    print(MODELS[number-1],count,"배치 검증 완료",path)
    return [dict(batches[i],trial=number) for i in range(count)]


def summarize_votes(labels):
    """05 판별보고서 evaluate()와 동일한 순서로 동률을 표기하고 Y/N 충돌은 보류한다."""
    counts = Counter(labels)
    top = max(counts.values(), default=0)
    modes = [v for v in ("Y", "N", "보류") if top and counts[v] == top]
    complete = len(labels) == len(MODELS) and all(v in ("Y", "N", "보류") for v in labels)
    conflict = counts["Y"] > 0 and counts["N"] > 0
    stable = modes[0] if complete and len(modes) == 1 and not conflict else "보류"
    return "/".join(modes), stable


def write_excel(path, headers, records, batches):
    from openpyxl import Workbook
    from openpyxl.cell import WriteOnlyCell
    import re
    wb=Workbook(write_only=True)
    names=MODELS+["보류대상","오류대상","모델비교","모델별통계"]
    sheets=[wb.create_sheet(n) for n in names]
    columns=headers+["공통코드 여부","판별근거","trial","batch","검증오류"]
    def append(ws,values):
        cells=[]
        for v in values:
            if isinstance(v,str):
                if len(v)>32767:
                    raise ValueError("Excel cell too long")
                c=WriteOnlyCell(ws,value=v)
                c.data_type="s"
                cells.append(c)
            else:
                cells.append(v)
        ws.append(cells)
    for ws in sheets[:3]+[sheets[4]]:
        ws.freeze_panes="A2"
        append(ws, columns)
    source={str(r["No"]).strip():r for r in records}
    votes={k:[] for k in source}
    reasons={k:[] for k in source}
    holds=0
    compare_headers=HEADERS[:5]+MODELS+["최빈판별","안정성기반판별"]
    hold_sheet=sheets[3]
    hold_sheet.freeze_panes="E2"
    for col,width in zip("ABCDEFGHIJKLMNO",[10,14,26,26,30,16,18,18,15,20,18,48,48,48,48]):
        hold_sheet.column_dimensions[col].width=width
    append(hold_sheet,compare_headers+["보류사유"]+[m+" 판별근거" for m in MODELS]+["데이터값"])
    append(sheets[5],compare_headers)
    for r in batches:
        body=r["model_response"].strip()
        if body.startswith("```") and body.endswith("```"):
            body=body.split("\n",1)[1][:-3].strip()
        results={str(v["No"]).strip():v for v in json.loads(body)}
        for entry in json.loads(r["data"]):
            key=str(entry["No"]).strip()
            v=results[key]
            label=v["공통코드 여부"].strip()
            votes[key].append(label)
            reason=re.sub(r"[\x00-\x08\x0b-\x0c\x0e-\x1f]"," ",v["판별근거"]).strip()
            reasons[key].append(reason)
            row=[source[key][k] for k in headers]+[label,reason,r["trial"],r["batch"],""]
            append(sheets[r["trial"]-1],row)
    for key,labels in votes.items():
        mode,stable=summarize_votes(labels)
        comparison=[source[key][h] for h in HEADERS[:5]]+labels+[mode,stable]
        append(sheets[5],comparison)
        if stable=="보류":
            cause="Y/N 충돌" if "Y" in labels and "N" in labels else "보류 2표 이상"
            append(hold_sheet,comparison+[cause]+reasons[key]+[source[key]["데이터값"]])
            holds+=1
    hold_sheet.auto_filter.ref=f"A1:O{holds+1}"
    append(sheets[6],["모델","Y","N","보류"])
    for i,model in enumerate(MODELS):
        counts=Counter(row[i] for row in votes.values())
        append(sheets[6],[model,counts["Y"],counts["N"],counts["보류"]])
    tmp=path.with_name(uuid4().hex+".tmp.xlsx")
    try:
        wb.save(tmp)
        check=load_workbook(tmp,read_only=True)
        try:
            if check.sheetnames!=names or any(sum(1 for _ in ws.values)!=n+1 for ws,n in zip(check,[len(records)]*3+[holds,0,len(records),3])):
                raise ValueError("Workbook verification failed")
        finally:
            check.close()
        import shutil
        with tmp.open("rb") as inp, path.open("xb") as out:
            try:
                shutil.copyfileobj(inp,out)
            except BaseException:
                out.close()
                path.unlink(missing_ok=True)
                raise
    finally:
        tmp.unlink(missing_ok=True)
    return holds



if __name__=="__main__":
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument("source",type=Path)
    for name in ("nemotron","glm","qwen"):
        p.add_argument(name,type=Path)
    p.add_argument("--max-rows",type=int,default=0,help="Reader의 Max Rows와 동일하게 지정 (0=전체, 10=첫 10건)")
    p.add_argument("--batch-size",type=int,default=20)
    p.add_argument("--output",type=Path,default=Path("03_ITER0_모델종합.xlsx"))
    a=p.parse_args()
    if a.max_rows<0 or a.batch_size<1 or a.output.exists() or a.output.suffix.lower()!=".xlsx":
        p.error("배치 크기와 새 xlsx 출력 경로를 확인하세요.")
    paths=list(map(journal,[a.nemotron,a.glm,a.qwen]))
    if len(set(paths))!=3:
        p.error("모델별로 서로 다른 응답 파일이 필요합니다.")
    headers,records,items=read_source(a.source,a.max_rows)
    print("판별 대상",len(records),"건 / 모델당 예상 배치",(len(items)+a.batch_size-1)//a.batch_size)
    batches=[]
    for number,path in enumerate(paths,1):
        batches.extend(read_model(path,items,a.batch_size,number))
    a.output.parent.mkdir(parents=True,exist_ok=True)
    print("안정성기반판별 보류 컬럼 수",write_excel(a.output,headers,records,batches))
    print(a.output.resolve())
