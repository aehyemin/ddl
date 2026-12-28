# 2026-12-21 ITER1 Flow 1: 02_ITER1_조회대상.xlsx -> DB Profiler.Source Table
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
    display_name = "ITER1 Read Excel"
    description = "ITER1 조회대상 또는 수집 필터링 완료된 취합결과 시트를 읽습니다."
    icon = "file-spreadsheet"
    name = "ITER1ReadExcel"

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
            value=1,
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
            value=False,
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

        # Preserve duplicate headers to detect ambiguity before pandas renames them.
        with pd.ExcelFile(self.excel_file) as book:
            if self.sheet_number > len(book.sheet_names):
                raise ValueError(f"Sheet Number 범위 초과: 총 {len(book.sheet_names)}개")
            title = book.sheet_names[self.sheet_number - 1]
            if title.startswith(("제외행_", "검토중단")) or "검토중단" in book.sheet_names:
                raise ValueError("제외행 또는 검토중단 파일입니다. 수집 대상 검토를 완료하세요.")
            raw = book.parse(title, header=None, dtype=str, keep_default_na=False)
        if raw.empty:
            raise ValueError(f"{title}: 빈 시트입니다.")

        def norm(value):
            return "".join(str(value).replace("\ufeff","").replace("\u200b","").split()).casefold()

        headers = [norm(v) for v in raw.iloc[0]]
        def find(label, aliases, required=False):
            hits = [i for i, v in enumerate(headers) if v in aliases]
            if len(hits) > 1:
                raise ValueError(f"{title}: {label} 헤더 중복. 열 번호 {[i+1 for i in hits]}")
            if not hits and required:
                raise ValueError(f"{title}: {label} 헤더 없음. 첫 행과 Sheet Number를 확인하세요.")
            return hits[0] if hits else None

        cols = {
            "No": find("No", ("no","no.")),
            "시스템": find("Schema 또는 시스템", ("schema","시스템"), True),
            "테이블": find("Table 또는 테이블", ("table","테이블"), True),
            "컬럼": find("실제 영문 컬럼명(Column 또는 컬럼)", ("column","columnname","컬럼","컬럼명"), True),
            "Column 설명": find("Column 설명", ("column설명","컬럼설명"), True),
            "데이터값": find("데이터값", ("데이터값",)),
            "고유값 개수": find("고유값 개수", ("고유값개수",)),
        }
        rows = raw.iloc[1:].copy()
        rows = rows.loc[rows.ne("").any(axis=1)]
        df = pd.DataFrame(index=rows.index)
        for label, pos in cols.items():
            df[label] = rows.iloc[:, pos] if pos is not None else ""
        if cols["No"] is None:
            df["No"] = [str(i) for i in range(1, len(df)+1)]
        df["원본행번호"] = rows.index + 1
        for label in ("No","시스템","테이블","컬럼","Column 설명"):
            df[label] = df[label].str.strip()
        if self.skip_classified:
            flag = find("공통코드여부 (없으면 Skip Classified OFF)", ("공통코드여부",), True)
            df = df.loc[rows.iloc[:,flag].str.strip().eq("")]
        if self.max_rows > 0:
            df = df.head(self.max_rows)
        if df.empty:
            raise ValueError(f"{title}: 읽을 데이터 행이 없습니다.")
        self.status = f"{title} / {len(df)}행 / No " + ("자동 생성" if cols["No"] is None else "유지")
        return DataFrame(df.reset_index(drop=True))
