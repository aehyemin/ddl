# 2026-12-16
# 목적: 기존 Batch Run 포트 연결 문제를 우회하고 기존 Merger와 호환되는 Table 반환.
# 입력: Profile Batch Builder.Table -> Table, Language Model.Language Model -> Language Model.
# 출력: Table -> Batch Result Merger.Batch Results.
# Column Name=data, Instruction=2026-12-16 공통코드 판별 지침 전체.
# 기존 Merger용 model_response, batch_index 및 원본 data/trial/batch/row_count 유지.
# Concurrency 기본 2. 모델 클라이언트의 동시 호출 호환성 문제 발생 시 1로 변경.
# 오류 배치도 보존하고 Merger에서 검증오류로 처리. 자동 재시도/중간 저장 없음.
# 승인된 내부 모델만 사용. 데이터/프롬프트/연결정보를 로그에 기록하지 않음.
import json
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from contextvars import copy_context
import pandas as pd
from lfx.custom import Component
from lfx.io import DataFrameInput, HandleInput, StrInput, MultilineInput, IntInput, Output
from lfx.schema import DataFrame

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

        ordered = [None] * len(rows)
        done = failed = 0
        self.log(f"START batches={len(rows)} concurrency={workers}")
        # 완료 순서와 상관없이 batch_index는 최초 입력 위치(0부터)를 유지.
        with ThreadPoolExecutor(max_workers=min(workers,len(rows))) as pool:
            futures = {
                pool.submit(copy_context().run,call,i,row): i
                for i,row in enumerate(rows)
            }
            for future in as_completed(futures):
                i = futures[future]
                item = future.result()
                ordered[i] = item
                done += 1
                failed += bool(item["runner_error"])
                self.log(f"batch {i+1}/{len(rows)} completed={done} ms={item['runner_ms']} status={'FAILED '+item['runner_error'] if item['runner_error'] else 'SUCCESS'}")
        self.status = f"{done} batches / {failed} failed / {time.monotonic()-started:.1f}s"
        self.log(self.status)
        return DataFrame(ordered)
