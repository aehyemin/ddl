# =============================================================================
# 목적: 원본 후보 Table을 일정 크기로 분할하고 반복 판별 요청을 생성한다.
# 입력: Read Excel의 Table, Batch Size(기본 100), Trial Count(기본 5).
# 출력: trial, batch, row_count, data(JSON 배열 문자열) 컬럼을 갖는 Table.
# 사용법: Langflow Custom Component 코드 편집창에 전체 코드를 붙여 넣는다.
# 연결: Read Excel -> Batch Builder -> Batch Run의 Table 입력.
#       Batch Run의 Column Name은 data로 설정한다.
# 예시: 3000행 / 100개씩 / 5회 = 150개 모델 요청용 행.
# 주의: 이 컴포넌트는 AI 호출이나 병렬 처리 자체를 수행하지 않는다.
#       실제 동시 실행 수는 Batch Run 및 모델 서버 설정에 따른다.
#       결과 통합 시 trial과 batch 식별자를 보존해야 한다.
# =============================================================================

import json

from lfx.custom import Component
from lfx.io import DataFrameInput, IntInput, Output
from lfx.schema import DataFrame


class BatchBuilder(Component):
    display_name = "Batch Builder"
    description = "후보 데이터 분할 및 반복 실행 구성"
    name = "BatchBuilder"

    inputs = [
        DataFrameInput(
            name="source_table",
            display_name="Source Table",
            required=True,
        ),
        IntInput(
            name="batch_size",
            display_name="Batch Size",
            value=100,
        ),
        IntInput(
            name="trial_count",
            display_name="Trial Count",
            value=5,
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
        df = self.source_table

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

        batches = []

        for trial in range(1, self.trial_count + 1):
            for start in range(
                0, len(records), self.batch_size
            ):
                chunk = records[
                    start:start + self.batch_size
                ]

                batches.append({
                    "trial": trial,
                    "batch": start // self.batch_size + 1,
                    "row_count": len(chunk),
                    "data": json.dumps(
                        chunk,
                        ensure_ascii=False,
                    ),
                })

        self.status = f"{len(batches)}개 요청 생성"

        return DataFrame(batches)
