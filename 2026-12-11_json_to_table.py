# =============================================================================
# 목적: LLM의 JSON 배열 문자열을 Langflow Table(DataFrame)로 변환.
# 입력: Language Model의 Model Response(Message).
# 출력: JSON 객체별 한 행을 갖는 DataFrame.
# 사용법: Custom Component 코드 편집창에 이 파일 전체를 붙여 넣는다.
# 연결: Language Model -> JSON to Table -> Write File (.xlsx).
# 주의: 순수 JSON 배열을 전제로 하며, 별도 정합성 검증이나 엑셀 저장은 하지 않는다.
# =============================================================================

import json

from lfx.custom.custom_component.component import Component
from lfx.io import MessageInput, Output
from lfx.schema import DataFrame


class JSONToTable(Component):
    display_name = "JSON to Table"
    description = "JSON 문자열을 테이블로 변환"
    name = "JSONToTable"

    inputs = [
        MessageInput(
            name="response",
            display_name="Model Response",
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
        text = self.response.text.strip()
        records = json.loads(text)
        return DataFrame(records)
