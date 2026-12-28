# 2026-12-18: 기존 공통코드 정의후보 XLSX에 원천 컬럼 타입/선언 길이 추가.
# 코드/공통코드 헤더 모두 허용. 시트명은 자동 감지하거나 Sheet Name으로 지정.
# 새 Langflow 플로우에 이 컴포넌트만 추가. LLM/표본 조회/원본 파일 변경 없음.
# ERP -> SAP (기존 retry_profiler와 동일). 모든 타입의 길이 조회: 문자형 기존 표기 유지, 나머지는 max_length 바이트.
from pathlib import Path
from zipfile import ZipFile
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from lfx.custom import Component
from lfx.io import StrInput, SecretStrInput, IntInput, Output
from lfx.schema import DataFrame

TYPE_HEADER = "원천 데이터 타입"
LENGTH_HEADER = "원천 데이터 길이"
SQL = (
    "SELECT TOP (2) t.name, bt.name, c.max_length FROM sys.objects o "
    "JOIN sys.schemas s ON s.schema_id=o.schema_id "
    "JOIN sys.columns c ON c.object_id=o.object_id "
    "JOIN sys.types t ON t.user_type_id=c.user_type_id "
    "LEFT JOIN sys.types bt ON bt.user_type_id=c.system_type_id "
    "AND bt.system_type_id=c.system_type_id "
    "WHERE o.type IN ('U','V') AND s.name=? AND o.name=? AND c.name=?"
)

def key_from(system, table, column):
    system, table, column = (str(x or "").strip() for x in (system, table, column))
    schema = {"ERP": "SAP"}.get(system.upper(), system)
    parts = [x.strip() for x in table.split(".")]
    if not schema or not column or len(parts) not in (1, 2) or not all(parts):
        raise ValueError("INVALID_IDENTIFIER")
    if len(parts) == 2 and parts[0].casefold() != schema.casefold():
        raise ValueError("SOURCE_SCHEMA_CONFLICT")
    return schema, parts[-1], column

def declared_length(base_type, max_length):
    # 기존 문자형 길이 표기 유지, 그 외 모든 타입은 SQL Server max_length(바이트).
    # text/ntext/image의 경우 max_length는 저장 포인터 길이일 수 있음.
    base = str(base_type or "").lower()
    n = int(max_length)
    if n == -1:
        return "MAX"
    return n // 2 if base in ("nchar", "nvarchar") else n

def choose_sheets(wb, sheet_name=""):
    if sheet_name.strip():
        if sheet_name.strip() not in wb.sheetnames:
            raise ValueError("지정한 Sheet Name이 존재하지 않습니다.")
        return [wb[sheet_name.strip()]]
    # 자동 선택: 기존 산출물의 전체 분할 시트를 우선 지원.
    sheets = [ws for ws in wb.worksheets
              if ws.title == "공통코드_정의후보" or ws.title.startswith("공통코드_정의후보_")]
    if sheets:
        return sheets
    # 사용자 양식은 시트명과 무관하게 첫 행의 식별키 및 코드 헤더로 찾는다.
    matches = []
    for ws in wb.worksheets:
        headers = [str(c.value or "").strip() for c in ws[1]]
        if all(headers.count(h) == 1 for h in ("시스템", "테이블", "컬럼")) and sum(headers.count(h) for h in ("코드", "공통코드")) == 1:
            matches.append(ws)
    if len(matches) != 1:
        raise ValueError("공통코드 후보 시트를 자동 선택할 수 없습니다. Sheet Name을 지정하세요.")
    return matches


def update_workbook(wb, cursor, log, sheet_name=""):
    sheets = choose_sheets(wb, sheet_name)
    jobs, failures, cache = [], [], {}
    for ws in sheets:
        headers = [str(c.value or "").strip() for c in ws[1]]
        for h in ("시스템", "테이블", "컬럼"):
            if headers.count(h) != 1:
                raise ValueError(f"{ws.title}: 필수 헤더 누락/중복: {h}")
        if sum(headers.count(h) for h in ("코드", "공통코드")) != 1:
            raise ValueError(f"{ws.title}: 코드 또는 공통코드 헤더가 하나 필요합니다.")
        for h in (TYPE_HEADER, LENGTH_HEADER):
            if headers.count(h) > 1:
                raise ValueError(f"{ws.title}: 중복 헤더: {h}")
            if h not in headers:
                headers.append(h)
                c = ws.cell(1, len(headers), h)
                c.fill = PatternFill("solid", fgColor="24476A")
                c.font = Font(bold=True, color="FFFFFF")
        si, ti, ci, dt, dl = [headers.index(h)+1 for h in
                              ("시스템", "테이블", "컬럼", TYPE_HEADER, LENGTH_HEADER)]
        ws.column_dimensions[get_column_letter(dt)].width = 22
        ws.column_dimensions[get_column_letter(dl)].width = 22
        last = ws.max_row
        for i in range(2, last+1):
            raw = tuple(ws.cell(i, j).value for j in (si, ti, ci))
            if not any(x is not None and str(x).strip() for x in raw):
                continue
            try:
                key = key_from(*raw)
            except ValueError as e:
                failures.append((*raw, str(e)))
                continue
            jobs.append((ws, i, dt, dl, key, raw))
            cache.setdefault(key, None)
        ws.auto_filter.ref = ws.dimensions
    for i, key in enumerate(cache, 1):
        try:
            hits = cursor.execute(SQL, *key).fetchall()
            if len(hits) != 1:
                cache[key] = (None, None, "METADATA_NOT_FOUND_OR_AMBIGUOUS")
            else:
                dtype, base, n = hits[0][:3]
                cache[key] = (str(dtype), declared_length(base or dtype, n), "")
        except Exception as exc:
            # 연결 문자열/SQL 오류 상세에 자격정보가 포함될 수 있어 유형만 기록.
            cache[key] = (None, None, type(exc).__name__)
        if i % 100 == 0 or i == len(cache):
            log(f"metadata {i}/{len(cache)}")
    success_rows = 0
    for ws, i, dt, dl, key, raw in jobs:
        dtype, length, error = cache[key]
        if error:
            failures.append((*raw, error))
            continue
        ws.cell(i, dt).value = dtype
        ws.cell(i, dt).data_type = "s"
        ws.cell(i, dl).value = length
        success_rows += 1
    unique_failures = list(dict.fromkeys(failures))
    if unique_failures:
        name = "메타데이터_조회오류"
        if name in wb.sheetnames:
            raise ValueError("기존 메타데이터_조회오류 시트가 있음. 원본 후보 파일을 사용하세요.")
        ws = wb.create_sheet(name)
        ws.append(["시스템", "테이블", "컬럼", "오류"])
        for item in unique_failures:
            ws.append(item)
            for c in ws[ws.max_row]:
                if c.data_type == "f":
                    c.data_type = "s"
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
    ok = sum(not result[2] for result in cache.values())
    return ok, len(cache), success_rows, len(unique_failures)

class CodeCandidateMetadata(Component):
    display_name = "Code Candidate Metadata"
    description = "Add source DB type and declared length to existing common-code candidate Excel"
    name = "CodeCandidateMetadata"
    inputs = [
        StrInput(name="file_path", display_name="Candidate Excel Path", required=True),
        SecretStrInput(name="connection_string", display_name="DB Connection String", required=True),
        StrInput(name="output_path", display_name="Output Excel Path", value="", required=False),
        StrInput(name="sheet_name", display_name="Sheet Name", value="", required=False),
        IntInput(name="timeout_seconds", display_name="Query Timeout Seconds", value=30),
    ]
    outputs = [Output(name="saved_file", display_name="Saved Excel", method="run")]

    def run(self) -> DataFrame:
        import pyodbc
        source = Path(self.file_path).expanduser().resolve()
        out = (Path(self.output_path).expanduser().resolve() if self.output_path.strip()
               else source.with_name(source.stem + "_metadata.xlsx"))
        if source.suffix.lower() != ".xlsx" or out.suffix.lower() != ".xlsx":
            raise ValueError("입력/출력은 .xlsx 파일이어야 합니다.")
        if out == source or out.exists():
            raise FileExistsError("새 출력 파일명을 지정하세요. 기존 파일은 변경하지 않습니다.")
        timeout = int(self.timeout_seconds)
        if not 1 <= timeout <= 120:
            raise ValueError("Query Timeout Seconds must be 1..120")
        secret = self.connection_string
        if hasattr(secret, "get_secret_value"):
            secret = secret.get_secret_value()
        wb = load_workbook(source)
        conn = cursor = None
        created = False
        try:
            try:
                if str(secret).strip().lower().startswith("mssql+pyodbc://"):
                    from sqlalchemy import create_engine
                    engine = create_engine(secret)
                    try:
                        args, kwargs = engine.dialect.create_connect_args(engine.url)
                        kwargs.update(timeout=timeout, autocommit=True)
                        conn = pyodbc.connect(*args, **kwargs)
                    finally:
                        engine.dispose()
                else:
                    conn = pyodbc.connect(secret, timeout=timeout, autocommit=True)
                conn.timeout = timeout
                cursor = conn.cursor()
            except Exception as e:
                raise RuntimeError("DB connection failed: " + type(e).__name__) from None
            ok, total, rows, errors = update_workbook(wb, cursor, self.log, self.sheet_name or "")
            expected = wb.sheetnames
            # 임시 파일 이동 대신 최종 경로에 직접 저장.
            with out.open("xb") as stream:
                created = True
                wb.save(stream)
            with ZipFile(out) as archive:
                if archive.testzip() is not None:
                    raise ValueError("엑셀 ZIP 검증 실패")
            check = load_workbook(out, read_only=True)
            try:
                if check.sheetnames != expected:
                    raise ValueError("엑셀 시트 검증 실패")
            finally:
                check.close()
            self.status = f"Complete: {ok}/{total} columns, {rows} rows, errors={errors}"
            return DataFrame([{"파일": str(out), "조회 성공 컬럼": ok,
                               "조회 대상 컬럼": total, "반영 행": rows, "오류 후보": errors}])
        except Exception:
            if created:
                out.unlink(missing_ok=True)
            raise
        finally:
            wb.close()
            if cursor is not None:
                try:
                    cursor.close()
                except Exception:
                    pass
            if conn is not None:
                try:
                    conn.close()
                except Exception:
                    pass
