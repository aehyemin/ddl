# 2026-12-16: Flow 2 전용 Profile Excel 읽기 컴포넌트.
# 입력: 최종 db_profiled.xlsx 절대경로, Max Rows(0=전체).
# 출력: Profile 시트의 전체 컬럼을 유지한 Table.
# 연결: Table -> Profile Batch Builder.Source Table 및 Batch Result Merger.Source Table.
# 기존 판정 여부에 따른 필터 없음. 원본 파일 수정/DB 조회 없음.
# Langflow 서버에서 접근 가능한 승인된 파일 경로 사용. openpyxl 필요.
from pathlib import Path
from collections import Counter
import pandas as pd
from openpyxl import load_workbook
from lfx.custom import Component
from lfx.io import StrInput, IntInput, Output
from lfx.schema import DataFrame

HEADERS = [
    "No", "시스템", "테이블", "컬럼", "Column 설명",
    "데이터값", "고유값 개수",
    "DB 조회 상태", "DB 데이터 타입", "DB 데이터 길이", "DB 표본 행수", "DB 고유값 개수",
    "DB NULL 개수", "DB NULL 비율", "DB 고유값 비율", "DB 상위값 JSON",
    "DB 생략 고유값 개수", "DB 조회 오류", "DB 조회 시간(ms)", "DB 문자열 NULL 개수", "DB 유효 데이터 개수", "DB 통합 NULL 비율", "판별 대상 여부", "자동 제외 사유", "DB 레코드 SHA256"
]

def normalize(value):
    return "".join(str(value).replace("\ufeff", "").replace("\u200b", "").split()).casefold()

class ProfileReadExcel(Component):
    display_name = "Profile Read Excel"
    description = "Read final DB Profile sheet for Flow 2; preserve all fields"
    name = "ProfileReadExcel"
    inputs = [
        StrInput(name="file_path", display_name="File Path", required=True),
        IntInput(name="max_rows", display_name="Max Rows", value=10),
    ]
    outputs = [Output(name="table", display_name="Table", method="read_profile")]

    def read_profile(self) -> DataFrame:
        path = Path(str(self.file_path).strip().strip('"')).expanduser().resolve()
        limit = int(self.max_rows)
        if limit < 0:
            raise ValueError("Max Rows must be >= 0")
        if not path.is_file():
            raise ValueError("File not found on Langflow server; check File Path")
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            if "Profile" not in wb.sheetnames:
                raise ValueError("Profile sheet not found; select final db_profiled.xlsx")
            rows = wb["Profile"].iter_rows(values_only=True)
            raw = list(next(rows, ()))
            if not raw:
                raise ValueError("Profile sheet is empty")
            names = [normalize(v) if v is not None else "" for v in raw]
            counts = Counter(n for n in names if n)
            missing = [h for h in HEADERS if counts[normalize(h)] == 0]
            duplicate = [h for h in HEADERS if counts[normalize(h)] > 1]
            if missing or duplicate:
                raise ValueError("필수 컬럼 누락: " + (", ".join(missing) or "없음")
                                 + "; 중복 필수 컬럼: " + (", ".join(duplicate) or "없음")
                                 + "; 실제 컬럼명: " + repr(raw))
            canonical = {normalize(h): h for h in HEADERS}
            indices = [i for i, n in enumerate(names) if n]
            headers = [canonical.get(names[i], str(raw[i]).strip()) for i in indices]
            if len(set(normalize(h) for h in headers)) != len(headers):
                raise ValueError("Profile contains duplicate named columns")
            data = []
            for row in rows:
                values = [row[i] if i < len(row) and row[i] is not None else "" for i in indices]
                if all(v == "" for v in values):
                    continue
                data.append(values)
                if limit and len(data) >= limit:
                    break
            if not data:
                raise ValueError("Profile has no candidate rows")
            df = pd.DataFrame(data, columns=headers, dtype=object)
            ids = df["No"].map(lambda v: str(v).strip())
            if ids.eq("").any() or ids.duplicated().any():
                raise ValueError("Profile contains blank or duplicate No")
            self.status = f"Profile: {len(df)} rows, {len(df.columns)} columns"
            # Use JSON-compatible native records; avoid mixed pandas object conversion.
            import json
            records = json.loads(df.to_json(orient="records", force_ascii=False, date_format="iso"))
            return DataFrame(records)
        finally:
            wb.close()
