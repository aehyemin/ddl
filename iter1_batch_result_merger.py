# =============================================================================
# 목적: Batch Run 응답을 검증하고 원본 후보와 병합하여 Trial별 Excel 저장용 Table 생성.
# 입력: Read Excel Table, Batch Builder Table, Batch Run Table.
# 설정: Response Column(기본 model_response), Input Column(기본 text_input),
#       Index Column(기본 batch_index), Index Base(기본 0).
# 출력: 원본 컬럼 + 공통코드 여부 + 판별근거 + trial/batch/검증오류.
# 연결: Read Excel -> Source Table, Batch Builder -> Batch Plan,
#       Batch Run -> Batch Results, 출력 Table -> Write File.
# 주의: batch_index가 실제 입력 행의 위치임을 소규모 테스트로 확인해야 한다.
#       동일 입력이 반복되므로 인덱스 없이 Trial을 추정하지 않는다.
#       오류 행은 보존하되 잘못된 판별값을 기입하지 않는다.
#       기본 Write File은 단일 시트 저장용이다. 별도 분리 스크립트로 Trial별 시트 생성.
# =============================================================================
import json
import re
import pandas as pd
from lfx.custom import Component
from lfx.io import DataFrameInput, HandleInput, StrInput, IntInput, Output
from lfx.schema import DataFrame

def norm(s):
    return re.sub(r"\s+", "", str(s)).casefold()

def col(columns, name, required=True):
    matches = [c for c in columns if norm(c) == norm(name)]
    if len(matches) > 1 or (required and not matches):
        raise ValueError(f"컬럼 확인 필요: {name}")
    return matches[0] if matches else None

def key(v):
    if v is None or isinstance(v, bool) or not isinstance(v, (str, int, float)) or pd.isna(v):
        raise ValueError("잘못된 No")
    s = str(v).strip()
    if not s:
        raise ValueError("No 공란")
    return s

def parse(value):
    if isinstance(value, list):
        records = value
    else:
        if not isinstance(value, str):
            raise ValueError("JSON 문자열이 아닙니다.")
        s = value.strip()
        if s.startswith("```") and s.endswith("```"):
            s = s.split("\n", 1)[1][:-3].strip()
        records = json.loads(s)
    if not isinstance(records, list) or any(not isinstance(x, dict) for x in records):
        raise ValueError("JSON 객체 배열이 아닙니다.")
    return records

def ids(records):
    return [key(r[col(r.keys(), "No")]) for r in records]

def merge(source, plan, responses, response_column, input_column, index_column, index_base):
    source = pd.DataFrame(source).copy()
    plan = pd.DataFrame(plan).reset_index(drop=True)
    responses = pd.DataFrame(responses)
    if source.empty or plan.empty:
        raise ValueError("원본 또는 배치 계획이 비어 있습니다.")
    no = col(source.columns, "No")
    decision = col(source.columns, "공통코드 여부", False) or "공통코드 여부"
    reason = col(source.columns, "판별근거", False) or "판별근거"
    reserved = {"trial", "batch", "검증오류"}
    if any(norm(c) in reserved for c in source.columns):
        raise ValueError("원본에 결과용 컬럼이 이미 존재합니다.")
    keys = [key(v) for v in source[no]]
    if len(set(keys)) != len(keys):
        raise ValueError("원본 No 중복")
    original = dict(zip(keys, source.to_dict("records")))
    response_col = col(responses.columns, response_column)
    input_col = col(responses.columns, input_column)
    index_col = col(responses.columns, index_column)
    assigned = {}
    for row in responses.to_dict("records"):
        raw = row[index_col]
        if isinstance(raw, bool) or not re.fullmatch(r"[+-]?\d+(?:\.0+)?", str(raw).strip()):
            raise ValueError(f"잘못된 배치 인덱스: {raw}")
        i = int(float(raw)) - index_base
        if not 0 <= i < len(plan) or i in assigned:
            raise ValueError(f"배치 인덱스 범위 오류 또는 중복: {raw}")
        assigned[i] = row

    output = []
    seen_plan = set()
    trial_keys = {}
    for i, p in enumerate(plan.to_dict("records")):
        trial, batch = int(p["trial"]), int(p["batch"])
        if (trial, batch) in seen_plan:
            raise ValueError("배치 계획 trial/batch 중복")
        seen_plan.add((trial, batch))
        expected = ids(parse(p["data"]))
        if len(expected) != int(p["row_count"]) or len(set(expected)) != len(expected):
            raise ValueError(f"배치 계획 No 중복/건수 오류: {trial}/{batch}")
        tk = trial_keys.setdefault(trial, set())
        if tk.intersection(expected) or not set(expected).issubset(original):
            raise ValueError(f"배치 계획 No 정합성 오류: {trial}/{batch}")
        tk.update(expected)
        result = {}
        errors = {}
        batch_error = ""
        try:
            if i not in assigned:
                raise ValueError("배치 응답 누락")
            row = assigned[i]
            # 원본 입력 JSON이 그대로 반환되는 환경에서 매칭을 교차 검증.
            if parse(row[input_col]) != parse(p["data"]):
                raise ValueError("반환 입력과 배치 계획 불일치")
            for r in parse(row[response_col]):
                k = key(r[col(r.keys(), "No")])
                if k not in expected:
                    raise ValueError(f"배치 원본 외 No: {k}")
                if k in result or k in errors:
                    result.pop(k, None)
                    errors[k] = "No 중복"
                    continue
                d = r.get(col(r.keys(), "공통코드 여부", False))
                why = r.get(col(r.keys(), "판별근거", False))
                if not isinstance(d, str) or d.strip() not in ("Y", "N", "보류"):
                    errors[k] = "판별값 오류"
                elif not isinstance(why, str) or not why.strip():
                    errors[k] = "판별근거 누락"
                else:
                    result[k] = (d.strip(), why.strip())
        except (ValueError, TypeError, KeyError, IndexError) as exc:
            batch_error = str(exc)
            result = {}
        for k in expected:
            error = batch_error or errors.get(k, "") or ("No 누락" if k not in result else "")
            d, why = result.get(k, ("", ""))
            record = dict(original[k])
            record.pop("원본행번호", None)
            record[decision] = "" if error else d
            record[reason] = "" if error else why
            record.update({"trial": trial, "batch": batch, "검증오류": error})
            output.append(record)
    for trial, tk in trial_keys.items():
        if tk != set(keys):
            raise ValueError(f"Trial {trial} 배치 계획이 전체 원본을 포함하지 않습니다.")
    return pd.DataFrame(output)

class BatchResultMerger(Component):
    display_name = "Batch Result Merger"
    description = "배치별 JSON 판별 결과 검증 및 원본 병합"
    name = "BatchResultMerger"
    inputs = [
        DataFrameInput(name="source_table", display_name="Source Table", required=True),
        DataFrameInput(name="batch_plan", display_name="Batch Plan", required=True),
        HandleInput(name="batch_results", display_name="Batch Results", input_types=["DataFrame", "Table"], required=True),
        StrInput(name="response_column", display_name="Response Column", value="model_response"),
        StrInput(name="input_column", display_name="Input Column", value="text_input"),
        StrInput(name="index_column", display_name="Index Column", value="batch_index"),
        IntInput(name="index_base", display_name="Index Base", value=0),
    ]
    outputs = [Output(name="table", display_name="Table", method="build")]
    def build(self) -> DataFrame:
        result = merge(self.source_table, self.batch_plan, self.batch_results,
                       self.response_column, self.input_column, self.index_column,
                       self.index_base)
        errors = int(result["검증오류"].ne("").sum())
        self.status = f"{len(result)}행 / 오류 {errors}행"
        return DataFrame(result)
