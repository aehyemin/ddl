# ITER1 Flow 2 복구 전용. 03 엑셀과 완료된 Runner의 responses.jsonl을 읽기만 한다.
# 기존 Flow와 별도로 실행한다. Language Model만 연결하고 동일한 판별 지침을 사용한다.
# 성공한 재판별은 별도 복구 폴더에 저장한다. 화면에는 경로 및 통계만 반환한다.
import hashlib
import json
import os
import time
from pathlib import Path
from collections import Counter
from uuid import uuid4
from contextlib import contextmanager
import pandas as pd
from openpyxl import load_workbook
from lfx.custom import Component
from lfx.io import StrInput, IntInput, HandleInput, MultilineInput, Output
from lfx.schema import DataFrame

@contextmanager
def worker_lock(path):
    # Permanent file: do not delete, rename or replace while any worker may exist.
    with path.open("a+b") as f:
        if os.name == "nt":
            import msvcrt
            f.seek(0)
            try:
                msvcrt.locking(f.fileno(),msvcrt.LK_NBLCK,1)
            except OSError:
                raise RuntimeError("Runner lock unavailable; worker may be active; do not delete runner.lock") from None
            try:
                yield
            finally:
                f.seek(0)
                msvcrt.locking(f.fileno(),msvcrt.LK_UNLCK,1)
        else:
            import fcntl
            try:
                fcntl.flock(f.fileno(),fcntl.LOCK_EX|fcntl.LOCK_NB)
            except OSError:
                raise RuntimeError("Runner lock unavailable; worker may be active; do not delete runner.lock") from None
            try:
                yield
            finally:
                fcntl.flock(f.fileno(),fcntl.LOCK_UN)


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


def read_source(path):
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        if wb.sheetnames[:3] != ["LLM 판별 대상","LLM 판별 비대상","미존재 및 조회 실패"]:
            raise ValueError("3시트 형식의 03 파일을 선택하세요.")
        rows = wb.worksheets[0].iter_rows(values_only=True)
        headers = list(next(rows))
        if not set(HEADERS).issubset(headers) or len(set(headers)) != len(headers):
            raise ValueError("03 헤더 확인 필요")
        records = [dict(zip(headers, ("" if v is None else v for v in row))) for row in rows if any(v is not None for v in row)]
    finally:
        wb.close()
    if not records or any(r["판별 대상 여부"]!="Y" or r["DB 조회 상태"]!="SUCCESS" for r in records):
        raise ValueError("LLM 판별 대상 시트를 확인하세요.")
    ids = [str(r["No"]).strip() for r in records]
    if len(set(ids)) != len(ids) or "" in ids:
        raise ValueError("03 No 중복 또는 공란")
    # Mirror the reader and builder JSON round trips, including numeric precision.
    data = json.loads(pd.DataFrame(records, dtype=object).to_json(orient="records", force_ascii=False, date_format="iso"))
    data = json.loads(pd.DataFrame(data).to_json(orient="records", force_ascii=False))
    fields = HEADERS[:17] + ["DB 유효 데이터 개수", "DB 문자열 NULL 개수"]
    return headers, records, [model_record({k:r[k] for k in fields}) for r in data]


def check_plan(path, items, size):
    count = (len(items)+size-1)//size
    batches = {}
    with path.open("rb") as fp:
        for line_no, line in enumerate(fp,1):
            if not line.endswith(b"\n"):
                raise ValueError("Incomplete checkpoint line")
            r = json.loads(line)
            i = r["batch_index"]
            if type(i) is not int or not 0 <= i < count*3:
                raise ValueError(f"Invalid index at line {line_no}")
            t,b = divmod(i,count)
            expected = items[b*size:(b+1)*size]
            if (r["trial"]!=t+1 or r["batch"]!=b+1 or r["mode"]!="LLM"
                    or r["row_count"]!=len(expected) or json.loads(r["data"])!=expected):
                raise ValueError(f"03/Runner input mismatch at batch_index={i}. Check original files and batch size.")
            if i in batches and not batches[i]["runner_error"]:
                raise ValueError(f"Duplicate successful batch {i}")
            if not isinstance(r["runner_error"],str):
                raise ValueError("Invalid error field")
            if not r["runner_error"]:
                validate_response(r["model_response"],expected)
            batches[i]=r
    if len(batches)!=3*count:
        raise ValueError(f"Checkpoint incomplete: {len(batches)}/{3*count}. No model calls made.")
    return [batches[i] for i in range(3*count)]


def request(model, instruction, r):
    prompt = instruction.strip() + "\n\n[입력 JSON]\n" + r["data"]
    response = model.invoke(prompt)
    body = getattr(response, "content", response)
    if isinstance(body, list):
        parts = []
        for part in body:
            if isinstance(part, str):
                parts.append(part)
            elif isinstance(part, dict) and part.get("type") == "text" and isinstance(part.get("text"), str):
                parts.append(part["text"])
        body = "".join(parts)
    if not isinstance(body, str) or not body.strip():
        raise ValueError("Empty or unsupported model response")
    validate_response(body, json.loads(r["data"]))
    return body


def write_excel(path, headers, records, batches):
    from openpyxl import Workbook
    from openpyxl.cell import WriteOnlyCell
    import re
    wb=Workbook(write_only=True)
    names=["Trial_1","Trial_2","Trial_3","보류대상","오류대상"]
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
    for ws in sheets:
        ws.freeze_panes="A2"
        append(ws, columns)
    source={str(r["No"]).strip():r for r in records}
    holds=0
    for r in batches:
        body=r["model_response"].strip()
        if body.startswith("```") and body.endswith("```"):
            body=body.split("\n",1)[1][:-3].strip()
        results={str(v["No"]).strip():v for v in json.loads(body)}
        for entry in json.loads(r["data"]):
            key=str(entry["No"]).strip()
            v=results[key]
            label=v["공통코드 여부"].strip()
            reason=re.sub(r"[\x00-\x08\x0b-\x0c\x0e-\x1f]"," ",v["판별근거"]).strip()
            row=[source[key][k] for k in headers]+[label,reason,r["trial"],r["batch"],""]
            append(sheets[r["trial"]-1],row)
            if label=="보류":
                append(sheets[3],row)
                holds+=1
    tmp=path.with_name(uuid4().hex+".tmp.xlsx")
    try:
        wb.save(tmp)
        check=load_workbook(tmp,read_only=True)
        try:
            if check.sheetnames!=names or any(sum(1 for _ in ws.values)!=n+1 for ws,n in zip(check,[len(records)]*3+[holds,0])):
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


class Iter1Recover04(Component):
    display_name = "ITER1 Recover 04"
    name = "Iter1Recover04"
    description = "Validate saved batches, retry failed batches only and write 04 locally."
    inputs = [
        StrInput(name="file_path",display_name="03 Excel Path",required=True),
        StrInput(name="journal",display_name="Responses JSONL Path",required=True),
        StrInput(name="output_directory",display_name="Output Directory",required=True),
        IntInput(name="batch_size",display_name="Original Batch Size",value=20),
        IntInput(name="max_failed",display_name="Max Failed Batches",value=4),
        MultilineInput(name="instruction",display_name="Instruction",required=True),
        StrInput(name="model_tag",display_name="Model Tag",required=True),
        HandleInput(name="model",display_name="Language Model",input_types=["LanguageModel"],required=True),
    ]
    outputs=[Output(name="saved",display_name="Saved Results",method="recover")]

    def recover(self)->DataFrame:
        def local(v):
            if not str(v).strip():
                raise ValueError("Missing path")
            return Path(str(v).strip().strip('"')).expanduser().resolve()
        journal=local(self.journal)
        root=local(self.output_directory)
        if not journal.is_file() or journal.name!="responses.jsonl" or root==journal.parent:
            raise ValueError("Select responses.jsonl and a separate output directory")
        if int(self.batch_size)<1 or not self.instruction.strip() or not self.model_tag.strip():
            raise ValueError("Check batch size, instruction and model tag")
        root.mkdir(exist_ok=True,parents=True)
        dest=root/"04_ITER1_판별결과.xlsx"
        if dest.exists():
            raise FileExistsError("Use a new output directory")
        with worker_lock(root/"recover.lock"):
            headers,records,items=read_source(local(self.file_path))
            batches=check_plan(journal,items,int(self.batch_size))
            del items
            failed=[r for r in batches if r["runner_error"]]
            self.log(f"Verified {len(batches)} batches, failed={len(failed)}")
            if len(failed)>int(self.max_failed):
                raise ValueError(f"Failed batches {len(failed)} exceed limit. No model calls made.")
            cache=root/"recovered"
            cache.mkdir(exist_ok=True)
            pending=[]
            calls=0
            for r in failed:
                ident=[str(journal),self.instruction.strip(),self.model_tag.strip(),r["batch_index"],r["data"]]
                key=hashlib.sha256(json.dumps(ident,ensure_ascii=False).encode()).hexdigest()
                p=cache/(key+".json")
                if p.exists():
                    body=p.read_text(encoding="utf-8")
                    validate_response(body,json.loads(r["data"]))
                else:
                    for attempt in range(3):
                        if attempt:
                            time.sleep(5 if attempt==1 else 15)
                        try:
                            calls+=1
                            body=request(self.model,self.instruction,r)
                            break
                        except Exception as exc:
                            self.log(f"Trial {r['trial']} batch {r['batch']} attempt={attempt+1} {type(exc).__name__}")
                    else:
                        pending.append((r["trial"],r["batch"]))
                        continue
                    tmp=p.with_suffix(".tmp")
                    tmp.write_text(body,encoding="utf-8")
                    tmp.replace(p)
                r.update(model_response=body,runner_error="")
            if pending:
                raise RuntimeError(f"Unresolved trial/batch: {pending}. Reuse this output directory.")
            holds=write_excel(dest,headers,records,batches)
            self.status=f"batches={len(batches)} recovered={len(failed)} calls={calls} errors=0"
            return DataFrame([{"경로":str(dest),"전체":3*len(records),"복구배치":len(failed),"호출수":calls,"보류":holds,"오류":0}])
