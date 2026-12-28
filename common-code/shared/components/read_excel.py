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

# 1. 라이브러리 불러오기
# 엑셀 읽기 및 테이블 데이터 처리
import pandas as pd

# Langflow 커스텀 컴포넌트 부모 클래스
from lfx.custom import Component
from lfx.io import (
    FileInput,  # 파일 업로드
    IntInput,   # 정수 입력
    BoolInput,  # True/False 토글
    Output,    # 출력 포트
)
# Langflow 테이블 데이터 형식
from lfx.schema import DataFrame


# 2. 컴포넌트 정의
class ReadExcelComponent(Component):
    # 화면 표시 이름, 설명, 아이콘, 내부 이름
    display_name = "Read Excel"
    description = "Excel Sheet Reader"
    icon = "file-spreadsheet"
    name = "ReadExcel"

    # 3. 입력 항목 정의
    inputs = [
        # 엑셀 파일 업로드 (xlsx만 허용, 필수)
        FileInput(
            name="excel_file",
            display_name="Excel File",
            file_types=["xlsx"],
            required=True,
        ),
        # 시트 번호: 사용자 기준 1부터 시작
        IntInput(
            name="sheet_number",
            display_name="Sheet Number",
            value=2,
        ),
        # 최대 처리 행 수: 0이면 전체
        IntInput(
            name="max_rows",
            display_name="Max Rows",
            value=10,
            info="0이면 전체 행 처리",
        ),
        # 기존 판별 행 제외 여부
        BoolInput(
            name="skip_classified",
            display_name="Skip Classified",
            value=True,
        ),
    ]

    # 4. 출력 항목: read_excel 함수의 반환값을 Table로 전달
    outputs = [
        Output(
            name="table_output",
            display_name="Table",
            method="read_excel",
        ),
    ]

    # 5. 실제 엑셀 읽기 함수
    def read_excel(self) -> DataFrame:
        # 5-1. 입력값 검증
        if self.sheet_number < 1:
            raise ValueError("시트 번호는 1 이상이어야 합니다.")
        if self.max_rows < 0:
            raise ValueError("행 개수는 0 이상이어야 합니다.")

        # 5-2. pandas로 엑셀 읽기
        df = pd.read_excel(
            self.excel_file,  # FileInput에서 받은 파일 경로
            sheet_name=self.sheet_number - 1,  # 2번째 시트 = 인덱스 1
            keep_default_na=False,  # null, NA 등의 문자열을 보존
            dtype=str,  # 데이터를 문자열로 읽기
            header=0,  # 첫 번째 행을 컬럼명으로 사용
        )

        # 5-3. 컬럼명 앞뒤 공백 제거
        df.columns = df.columns.str.strip()

        # 5-4. 필터링 전 원본 엑셀 행번호 보존
        # 첫 번째 행은 헤더, 실제 데이터는 2행부터 시작
        df["원본행번호"] = df.index + 2

        # 5-5. 이미 판별된 행 제외
        if self.skip_classified:
            # 필수 컬럼 확인
            if "공통코드여부" not in df.columns:
                raise ValueError(
                    "공통코드여부 컬럼을 찾을 수 없습니다."
                )
            # 공란 또는 공백만 있는 행을 선택
            # Y, N, 보류 등이 입력된 행은 제외
            df = df[
                df["공통코드여부"].str.strip() == ""
            ]

        # 5-6. 필터링 후 최대 행 수 제한
        # 0이면 전체 행 유지
        if self.max_rows > 0:
            df = df.head(self.max_rows)

        # 5-7. DataFrame 인덱스 재정렬
        # 원본행번호 컬럼은 그대로 유지
        df = df.reset_index(drop=True)

        # 5-8. 컴포넌트 상태에 추출 행 수 표시
        self.status = f"Loaded: {len(df)} rows"

        # 5-9. pandas DataFrame을 Langflow DataFrame으로 변환
        return DataFrame(df)
