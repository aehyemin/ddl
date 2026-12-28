# =============================================================================
# 목적: LLM JSON 배열을 검증하고 이번 실행의 원본 Table에 No 기준으로 병합.
# 입력 1: Language Model의 Model Response(Message).
# 입력 2: Read Excel의 Table(LLM에 전달한 동일 배치).
# 출력: 원본 컬럼 순서/데이터 유지 + 공통코드 여부 및 판별근거.
# 사용법: Custom Component 코드 전체 교체 후 Source Table 포트 연결.
# 연결: Read Excel -> Source Table, Language Model -> Model Response,
#       JSON to Table -> Write File (.xlsx).
# 검증: 원본/결과 No 공란/중복, 누락, 원본 외 No, 판별값/근거 검증.
# 오류 발생 시 결과 반환을 중단한다. 원본 파일을 직접 수정하지 않는다.
# 주의: 원본행번호는 Reader가 추가한 내부 컬럼이므로 출력에서 제외한다.
#       표준화비고와 코드그룹 등 다른 컬럼은 변경하지 않는다.
#       Excel 파일의 셀 서식과 다른 시트는 복제하지 않는다.
#       No는 고유 식별자이며, 문자열 변환 후 앞뒤 공백만 제거해 비교한다.
# =============================================================================

import json
import re

import pandas as pd
from lfx.custom.custom_component.component import Component
from lfx.io import MessageInput, DataFrameInput, Output
from lfx.schema import DataFrame


def normalize_header(value):
    return re.sub(r"\s+", "", str(value)).casefold()


def find_column(columns, target, required=True):
    matches = [c for c in columns
               if normalize_header(c) == normalize_header(target)]
    if len(matches) > 1:
        raise ValueError(f"중복 컬럼: {target}")
    if not matches:
        if required:
            raise ValueError(f"필수 컬럼 없음: {target}")
        return None
    return matches[0]


def normalize_no(value):
    if value is None or isinstance(value, bool):
        raise ValueError("No 공란 또는 잘못된 타입")
    if not isinstance(value, (str, int, float)) or pd.isna(value):
        raise ValueError("No 공란 또는 잘못된 타입")
    key = str(value).strip()
    if not key:
        raise ValueError("No 공란")
    return key


def merge_results(source, response_text):
    df = pd.DataFrame(source).copy()
    if df.empty:
        raise ValueError("원본 배치가 비어 있습니다.")

    no_col = find_column(df.columns, "No")
    decision_col = find_column(df.columns, "공통코드 여부")
    reason_col = find_column(df.columns, "판별근거", required=False)

    source_keys = [normalize_no(v) for v in df[no_col]]
    if len(set(source_keys)) != len(source_keys):
        raise ValueError("원본 배치에 No 중복이 있습니다.")

    text = response_text.strip()
    # 순수 JSON 배열과 JSON 코드 블록만 허용.
    if text.startswith("```") and text.endswith("```"):
        parts = text.split("\n", 1)
        if len(parts) != 2:
            raise ValueError("잘못된 JSON 코드 블록")
        text = parts[1][:-3].strip()

    records = json.loads(text)
    if not isinstance(records, list):
        raise ValueError("JSON 배열이 아닙니다.")

    results = {}
    for row in records:
        if not isinstance(row, dict):
            raise ValueError("JSON 배열에 객체가 아닌 항목이 있습니다.")
        no_key = find_column(row.keys(), "No")
        decision_key = find_column(row.keys(), "공통코드 여부")
        reason_key = find_column(row.keys(), "판별근거")
        key = normalize_no(row[no_key])

        if key in results:
            raise ValueError(f"LLM 결과 No 중복: {key}")
        decision = row[decision_key]
        reason = row[reason_key]
        if not isinstance(decision, str) or decision.strip() not in ("Y", "N", "보류"):
            raise ValueError(f"잘못된 판별값: No={key}")
        if not isinstance(reason, str) or not reason.strip():
            raise ValueError(f"판별근거 공란 또는 타입 오류: No={key}")
        results[key] = (decision.strip(), reason.strip())

    missing = [k for k in source_keys if k not in results]
    source_set = set(source_keys)
    extra = [k for k in results if k not in source_set]
    if missing or extra:
        raise ValueError(f"No 정합성 오류: 누락={missing}, 원본 외={extra}")

    if reason_col is None:
        reason_col = "판별근거"
    df[decision_col] = [results[k][0] for k in source_keys]
    df[reason_col] = [results[k][1] for k in source_keys]

    # Reader가 내부적으로 추가한 엑셀 행 번호는 산출물에서 제거.
    df = df.drop(columns=["원본행번호"], errors="ignore")
    return df


class JSONToTable(Component):
    display_name = "JSON to Table"
    description = "JSON 판별 결과 검증 및 원본 데이터 병합"
    name = "JSONToTable"

    inputs = [
        MessageInput(
            name="response",
            display_name="Model Response",
            required=True,
        ),
        DataFrameInput(
            name="source_table",
            display_name="Source Table",
            required=True,
        ),
    ]

    outputs = [
        Output(
            name="table",
            display_name="Table",
            method="convert",
        ),
    ]

    def convert(self) -> DataFrame:
        result = merge_results(self.source_table, self.response.text)
        self.status = f"{len(result)}건 검증 및 병합 완료"
        return DataFrame(result)
