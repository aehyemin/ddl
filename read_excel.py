# =============================================================================
# Langflow 엑셀 전용 Reader
# 목적: 지정한 엑셀 시트를 읽고 미판별 후보를 추출하여 Parser에 전달한다.
# 사용법: Langflow Custom Component 코드 편집창에 전체 코드를 붙여 넣는다.
# 입력: Excel File(xlsx), Sheet Number(기본 2), Max Rows(기본 10, 0=전체),
#       Skip Classified(기본 ON, 공통코드여부가 공란인 행만 추출).
# 출력: Langflow DataFrame(Table). 원본행번호 추가, 문자열 null 보존.
# 필요 패키지: pandas, openpyxl, lfx (Langflow 실행 환경).
# 주의: 현재 코드는 첫 번째 행(header=0)을 헤더로 가정하고,
#       필터 컬럼명을 '공통코드여부'로 가정한다.
#       실제 헤더 위치/이름이 다르면 header, 원본행번호 계산, 필터 조건을 수정한다.
#       원본 엑셀은 변경하지 않는다.
# =============================================================================

import pandas as pd

from lfx.custom import Component
from lfx.io import (
    FileInput,
    IntInput,
    BoolInput,
    Output,
)
from lfx.schema import DataFrame


class ReadExcelComponent(Component):
    display_name = "Read Excel"
    description = "Excel Sheet Reader"
    icon = "file-spreadsheet"
    name = "ReadExcel"

    inputs = [
        FileInput(
            name="excel_file",
            display_name="Excel File",
            file_types=["xlsx"],
            required=True,
        ),
        IntInput(
            name="sheet_number",
            display_name="Sheet Number",
            value=2,
        ),
        IntInput(
            name="max_rows",
            display_name="Max Rows",
            value=10,
            info="0이면 전체 행 처리",
        ),
        BoolInput(
            name="skip_classified",
            display_name="Skip Classified",
            value=True,
        ),
    ]

    outputs = [
        Output(
            name="table_output",
            display_name="Table",
            method="read_excel",
        ),
    ]

    def read_excel(self) -> DataFrame:
        if self.sheet_number < 1:
            raise ValueError("시트 번호는 1 이상이어야 합니다.")
        if self.max_rows < 0:
            raise ValueError("행 개수는 0 이상이어야 합니다.")

        df = pd.read_excel(
            self.excel_file,
            sheet_name=self.sheet_number - 1,
            keep_default_na=False,
            dtype=str,
            header=0,
        )

        df.columns = df.columns.str.strip()

        df["원본행번호"] = df.index + 2

        if self.skip_classified:
            if "공통코드여부" not in df.columns:
                raise ValueError(
                    "공통코드여부 컬럼을 찾을 수 없습니다."
                )
            df = df[
                df["공통코드여부"].str.strip() == ""
            ]

        if self.max_rows > 0:
            df = df.head(self.max_rows)

        df = df.reset_index(drop=True)

        self.status = f"Loaded: {len(df)} rows"

        return DataFrame(df)
