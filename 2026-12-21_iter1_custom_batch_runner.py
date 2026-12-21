# 2026-12-16
# 목적: 기존 Batch Run 포트 연결 문제를 우회하고 기존 Merger와 호환되는 Table 반환.
# 입력: Profile Batch Builder.Table -> Table, Language Model.Language Model -> Language Model.
# 출력: Table -> Batch Result Merger.Batch Results.
# Column Name=data, Instruction=2026-12-16 공통코드 판별 지침 전체.
# 기존 Merger용 model_response, batch_index 및 원본 data/trial/batch/row_count 유지.
# Concurrency 기본 2. 모델 클라이언트의 동시 호출 호환성 문제 발생 시 1로 변경.
# 오류 배치도 보존하고 Merger에서 검증오류로 처리. 자동 재시도 없음. 배치별 체크포인트 및 자동 재개 지원.
# 동일 입력/프롬프트/Model Tag/모델 설정은 같은 폴더 사용. 모델 변경 시 Model Tag 변경.
# runner.lock 삭제 금지. 승인된 내부 경로에 모델 응답 저장.
# 승인된 내부 모델만 사용. 데이터/프롬프트/연결정보를 로그에 기록하지 않음.
import json
import time
import os
import hashlib
from pathlib import Path
from contextlib import contextmanager
from concurrent.futures import ThreadPoolExecutor, as_completed
from contextvars import copy_context
import pandas as pd
from lfx.custom import Component
from lfx.io import DataFrameInput, HandleInput, StrInput, MultilineInput, IntInput, Output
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


def iter1_exception(row):
    if row.get("DB 조회 상태") != "FAILED":
        return ""
    def compact(v):
        return "".join(str(v).upper().split())
    system = compact(row.get("시스템"))
    table = str(row.get("테이블", "")).strip().rsplit(".", 1)[-1].upper()
    column = str(row.get("컬럼", "")).strip().upper()
    err = compact(row.get("DB 조회 오류"))
    if system == "SRM" and table == "ESIFCST" and err == "COLUMN_NOT_FOUND_OR_NOT_VISIBLE":
        return "SRM 원천 컬럼 미존재"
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


class CustomBatchRunner(Component):
    display_name = "Custom Batch Runner"
    description = "Run LLM batches with compatible DataFrame output"
    name = "CustomBatchRunner"

    inputs = [
        DataFrameInput(name="source_table", display_name="Table", required=True),
        HandleInput(name="model", display_name="Language Model", input_types=["LanguageModel"], required=True),
        StrInput(name="column_name", display_name="Column Name", value="data"),
        MultilineInput(name="instruction", display_name="Instruction", required=True),
        IntInput(name="concurrency", display_name="Concurrency", value=2),
        StrInput(name="checkpoint_directory", display_name="Checkpoint Directory", value="./judge_checkpoints"),
        StrInput(name="model_tag", display_name="Model Tag", required=True),
    ]
    outputs = [
        Output(name="table", display_name="Table", method="run_batches"),
    ]

    def run_batches(self) -> DataFrame:
        df = pd.DataFrame(self.source_table).reset_index(drop=True).copy()
        if df.empty:
            raise ValueError("Empty batch plan")
        if self.column_name not in df.columns:
            raise ValueError("Column Name not found")
        if any(c in df.columns for c in ("model_response", "batch_index", "runner_error", "runner_ms")):
            raise ValueError("Reserved output column already exists")
        workers = int(self.concurrency)
        if not 1 <= workers <= 10:
            raise ValueError("Concurrency must be 1..10")
        instruction = str(self.instruction or "").strip()
        if not instruction:
            raise ValueError("Instruction is empty")
        rows = df.to_dict("records")
        model = self.model
        started = time.monotonic()
        tag = str(self.model_tag or '').strip()
        if not tag:
            raise ValueError('Model Tag is required; identify model and settings')
        # Avoid serializing credentials or client objects; tag must identify deployment/settings.
        identity = {'version': 2, 'rows': rows, 'instruction': instruction, 'column': self.column_name, 'model_tag': tag}
        fingerprint = hashlib.sha256(json.dumps(identity, ensure_ascii=False, sort_keys=True, allow_nan=False, default=str).encode('utf-8')).hexdigest()
        root = Path(str(self.checkpoint_directory).strip().strip(chr(34))).expanduser().resolve()
        root.mkdir(parents=True, exist_ok=True)
        folder = root / fingerprint
        folder.mkdir(exist_ok=True)
        self.log('Checkpoint folder: ' + str(folder))

        def call(i, row):
            t = time.monotonic()
            result = {**row, "batch_index": i, "model_response": "", "runner_error": ""}
            try:
                payload = row[self.column_name]
                if not isinstance(payload, str):
                    payload = json.dumps(payload, ensure_ascii=False)
                parsed = json.loads(payload)
                if not isinstance(parsed, list):
                    raise ValueError("Batch input must be JSON array")
                mode = row.get("mode","LLM")
                if mode == "AUTO_EXCEPTION":
                    if not parsed or not all(iter1_exception(r) for r in parsed):
                        raise ValueError("Invalid AUTO_EXCEPTION batch")
                    result["model_response"] = json.dumps([
                        {"No": r["No"], "공통코드 여부": "N", "판별근거": "자동 제외: " + iter1_exception(r) + " (LLM 미호출)"}
                        for r in parsed], ensure_ascii=False)
                    result["runner_ms"] = round((time.monotonic()-t)*1000,3)
                    return result
                if mode == "AUTO_LONG":
                    if not parsed or any(r["DB 조회 상태"] != "FAILED" or r["DB 조회 오류"] != "VALUE_TOO_LONG" for r in parsed):
                        raise ValueError("Invalid AUTO_LONG batch")
                    result["model_response"] = json.dumps([
                        {"No": r["No"], "공통코드 여부": "N", "판별근거": "자동 제외: VALUE_TOO_LONG (LLM 미호출)"}
                        for r in parsed], ensure_ascii=False)
                    result["runner_ms"] = round((time.monotonic()-t)*1000,3)
                    return result
                if mode == "AUTO_NULL":
                    for r in parsed:
                        if (r["DB 조회 상태"] != "SUCCESS" or int(r["DB 표본 행수"]) <= 0
                            or int(r["DB 유효 데이터 개수"]) != 0
                            or int(r["DB NULL 개수"]) + int(r["DB 문자열 NULL 개수"]) != int(r["DB 표본 행수"])):
                            raise ValueError("Invalid AUTO_NULL batch")
                    result["model_response"] = json.dumps([
                        {"No": r["No"], "공통코드 여부": "N",
                         "판별근거": "자동 제외: 샘플 기준 SQL NULL 또는 문자열 NULL 100% (LLM 미호출)"}
                        for r in parsed], ensure_ascii=False)
                    result["runner_ms"] = round((time.monotonic()-t)*1000,3)
                    return result
                if mode != "LLM":
                    raise ValueError("Unknown batch mode")
                # Instruction과 입력 데이터의 경계를 명확히 구분. 템플릿 치환 불필요.
                prompt = instruction + "\n\n[입력 JSON]\n" + payload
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
                result["model_response"] = body
            except Exception as exc:
                result["runner_error"] = type(exc).__name__
                # 빈 응답을 기존 Merger가 오류로 기록한다. 임의 Y/N 생성 금지.
                result["model_response"] = ""
            result["runner_ms"] = round((time.monotonic()-t)*1000,3)
            return result

        with worker_lock(folder / "runner.lock"):
            return self._run_checkpoint(folder, rows, workers, call, started)

    def _run_checkpoint(self, folder, rows, workers, call, started):
        ordered = [None] * len(rows)
        path = folder / "responses.jsonl"
        with path.open("a+b") as fp:
            fp.seek(0)
            while True:
                offset = fp.tell()
                raw = fp.readline()
                if not raw:
                    break
                if not raw.endswith(b"\n"):
                    fp.truncate(offset)
                    fp.flush()
                    os.fsync(fp.fileno())
                    break
                item = json.loads(raw)
                i = item["batch_index"]
                if type(i) is not int or not 0 <= i < len(rows) or ordered[i] is not None:
                    raise ValueError("Checkpoint index invalid or duplicate")
                if any(item.get(k) != v for k,v in rows[i].items()):
                    raise ValueError("Checkpoint input mismatch")
                if not isinstance(item.get("model_response"),str) or not isinstance(item.get("runner_error"),str):
                    raise ValueError("Checkpoint response invalid")
                ordered[i] = item
            done = sum(x is not None for x in ordered)
            failed = sum(bool(x["runner_error"]) for x in ordered if x is not None)
            resumed = done
            with (folder/"progress.log").open("a",encoding="utf-8") as lf:
                def log(msg):
                    lf.write(f"+{time.monotonic()-started:.1f}s {msg}\n")
                    lf.flush()
                    self.log(msg)
                log(f"START batches={len(rows)} LLM={sum(r.get('mode','LLM')=='LLM' for r in rows)} AUTO_NULL={sum(r.get('mode')=='AUTO_NULL' for r in rows)} resume={done} concurrency={workers}")
                remaining = [(i,row) for i,row in enumerate(rows) if ordered[i] is None]
                if remaining:
                    # Only the coordinator writes checkpoints; completion order can differ.
                    with ThreadPoolExecutor(max_workers=min(workers,len(remaining))) as pool:
                        futures = {pool.submit(copy_context().run,call,i,row): i for i,row in remaining}
                        for future in as_completed(futures):
                            i = futures[future]
                            item = future.result()
                            fp.write((json.dumps(item,ensure_ascii=False,allow_nan=False,default=str)+"\n").encode("utf-8"))
                            fp.flush()
                            os.fsync(fp.fileno())
                            ordered[i] = item
                            done += 1
                            failed += bool(item["runner_error"])
                            eta = (time.monotonic()-started)/(done-resumed)*(len(rows)-done)
                            log(f"batch {i+1}/{len(rows)} completed={done} failed={failed} ms={item['runner_ms']} eta_s={eta:.0f} status={'FAILED '+item['runner_error'] if item['runner_error'] else 'SUCCESS'}")
                self.status = f"{done} batches / {failed} failed / {time.monotonic()-started:.1f}s"
                log("END " + self.status)
        return DataFrame(ordered)
