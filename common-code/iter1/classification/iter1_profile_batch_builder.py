# 2026-12-21: LLM 판별 대상 시트 전용. 기본 배치 20, Trial 3. 원본 소스는 Merger에 별도 연결.
# =============================================================================
# 목적: 원본 후보 Table을 일정 크기로 분할하고 반복 판별 요청을 생성한다.
# 입력: Read Excel의 Table, Batch Size(기본 20), Trial Count(기본 3).
# 출력: trial, batch, row_count, data(JSON 배열 문자열) 컬럼을 갖는 Table.
# 사용법: Langflow Custom Component 코드 편집창에 전체 코드를 붙여 넣는다.
# 연결: Read Excel -> Batch Builder -> Batch Run의 Table 입력.
#       Batch Run의 Column Name은 data로 설정한다.
# 예시: 3000행 / 20개씩 / 3회 = 450개 모델 요청용 행.
# 주의: 이 컴포넌트는 AI 호출이나 병렬 처리 자체를 수행하지 않는다.
#       실제 동시 실행 수는 Batch Run 및 모델 서버 설정에 따른다.
#       결과 통합 시 trial과 batch 식별자를 보존해야 한다.
# =============================================================================

import json

from lfx.custom import Component
from lfx.io import DataFrameInput, IntInput, Output
from lfx.schema import DataFrame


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


class ProfileBatchBuilder(Component):
    display_name = "Profile Batch Builder"
    description = "후보 데이터 분할 및 반복 실행 구성"
    name = "ProfileBatchBuilder"

    inputs = [
        DataFrameInput(
            name="source_table",
            display_name="Source Table",
            required=True,
        ),
        IntInput(
            name="batch_size",
            display_name="Batch Size",
            value=20,
        ),
        IntInput(
            name="trial_count",
            display_name="Trial Count",
            value=3,
        ),
    ]

    outputs = [
        Output(
            name="table",
            display_name="Table",
            method="build_batches",
        ),
    ]

    def build_batches(self) -> DataFrame:
        df = self.source_table.copy()
        fields = ["No","시스템","테이블","컬럼","Column 설명","데이터값","고유값 개수","DB 조회 상태","DB 데이터 타입","DB 데이터 길이","DB 표본 행수","DB 고유값 개수","DB NULL 개수","DB NULL 비율","DB 고유값 비율","DB 상위값 JSON","DB 생략 고유값 개수"]
        def norm(v): return "".join(str(v).split()).casefold()
        mapping = {}
        for field in fields:
            hits = [c for c in df.columns if norm(c)==norm(field)]
            if len(hits)!=1:
                raise ValueError("Required header: "+field)
            mapping[hits[0]]=field
        for field in ["DB 조회 오류","판별 대상 여부","DB 유효 데이터 개수","DB 문자열 NULL 개수","자동 제외 사유"]:
            hits = [c for c in df.columns if norm(c)==norm(field)]
            if len(hits)!=1:
                raise ValueError("NULL 판별 컬럼 누락/중복: "+field+"; 최신 iter1_profile_to_excel.py로 다시 변환하세요.")
            mapping[hits[0]]=field
        df = df[list(mapping)].rename(columns=mapping)
        # No와 기존 업무 정보 유지. 기존 판정/실행 시간/오류 상세는 모델에 전달하지 않음.
        # DB 상위값은 이미 프로파일러에서 20개로 제한됨.

        if self.batch_size < 1 or self.trial_count < 1:
            raise ValueError("설정값은 1 이상이어야 합니다.")

        if df.empty:
            raise ValueError("입력 데이터가 없습니다.")

        records = json.loads(
            df.to_json(
                orient="records",
                force_ascii=False,
            )
        )

        auto, llm, long_values, exceptions = [], [], [], []
        for record in records:
            flag = record.pop("판별 대상 여부")
            why = record.pop("자동 제외 사유")
            if flag == "N" and why and why == iter1_exception(record):
                exceptions.append(record)
                continue
            error = record.pop("DB 조회 오류")
            if record["DB 조회 상태"] == "FAILED" and error == "VALUE_TOO_LONG":
                if flag != "N" or why != error:
                    raise ValueError("VALUE_TOO_LONG 처리 버전으로 03 파일을 다시 생성하세요.")
                long_values.append({**record, "DB 조회 오류": error})
                continue
            if flag not in ("Y","N"):
                raise ValueError("Invalid 판별 대상 여부")
            if flag == "N":
                if (record["DB 조회 상태"] != "SUCCESS"
                    or int(record["DB 표본 행수"]) <= 0
                    or int(record["DB 유효 데이터 개수"]) != 0
                    or int(record["DB NULL 개수"]) + int(record["DB 문자열 NULL 개수"]) != int(record["DB 표본 행수"])
                    or why != "샘플 기준 SQL NULL 또는 문자열 NULL 100%"):
                    raise ValueError("Invalid automatic exclusion profile")
                auto.append(record)
            else:
                llm.append(model_record(record))
        batches = []

        for trial in range(1, self.trial_count + 1):
            batch = 0
            for mode, items in (("LLM", llm), ("AUTO_NULL", auto), ("AUTO_LONG", long_values), ("AUTO_EXCEPTION", exceptions)):
                for start in range(0, len(items), self.batch_size):
                    chunk = items[start:start + self.batch_size]
                    batch += 1
                    batches.append({
                        "trial": trial, "batch": batch, "row_count": len(chunk),
                        "mode": mode, "data": json.dumps(chunk, ensure_ascii=False, separators=(",", ":")),
                    })

        self.status = (f"LLM 후보 {len(llm)} / NULL 자동 제외 {len(auto)} / 장문 자동 제외 {len(long_values)} / 예외 {len(exceptions)} / "
                       f"LLM 요청 {sum(b['mode']=='LLM' for b in batches)} / Trial {self.trial_count}")

        return DataFrame(batches)
