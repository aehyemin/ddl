# 목적: Batch Result Merger 결과 중 DB 추가 조회가 필요한 후보를 추출한다.
# 입력: Batch Result Merger의 Table (원본 정보, 판별값, 판별근거, trial, batch, 검증오류).
# 출력: Query Candidates (DB 조회 후보 Table, 원본 컬럼 유지, DB조회사유 추가).
# 연결: Batch Result Merger.Table -> DB Query Selector.Source Table
#       DB Query Selector.Query Candidates -> Write File (테스트용)
# 기준: 기본적으로 검증오류가 없고 공통코드 여부가 보류인 행만 선택.
#       판별 오류 행은 DB 조회가 아니라 LLM 재처리 대상으로 남긴다.
#       trial/batch/No를 보존하고 시행 간 중복을 제거하지 않는다.
# 주의: 보류가 모두 DB로 해결 가능한 것은 아니다. 조회 필요성의 임시 기준이다.
#       이 컴포넌트는 SQL 생성/실행을 하지 않는다. 원본 결과도 변경하지 않는다.
import pandas as pd
from lfx.custom import Component
from lfx.io import DataFrameInput, Output
from lfx.schema import DataFrame

def select_candidates(source):
    df = pd.DataFrame(source).copy()
    def find(name):
        target = "".join(name.split()).casefold()
        hits = [c for c in df.columns if "".join(str(c).split()).casefold() == target]
        if len(hits) != 1:
            raise ValueError(f"컬럼 확인 필요: {name}")
        return hits[0]
    decision = find("공통코드 여부")
    error = find("검증오류")
    no = find("No")
    trial = find("trial")
    batch = find("batch")
    reason = find("판별근거")
    system = find("시스템")
    table = find("테이블")
    column = find("컬럼")
    def clean(series):
        return series.fillna("").astype(str).str.strip()
    if df.empty:
        raise ValueError("입력 결과가 비어 있습니다.")
    if df.duplicated([trial, no]).any():
        raise ValueError("동일 Trial 내 No 중복")
    valid = clean(df[error]).eq("")
    hold = clean(df[decision]).eq("보류")
    metadata_ok = pd.Series(True, index=df.index)
    for c in [no, trial, batch, system, table, column, reason]:
        metadata_ok &= clean(df[c]).ne("")
    selected = df.loc[valid & hold & metadata_ok].copy()
    selected["DB조회사유"] = "샘플 기반 보류: " + clean(selected[reason])
    stats = {
        "total": len(df),
        "selected": len(selected),
        "invalid": int((~valid).sum()),
        "missing_metadata": int((valid & hold & ~metadata_ok).sum()),
    }
    return selected.reset_index(drop=True), stats

class DBQuerySelector(Component):
    display_name = "DB Query Selector"
    description = "검증된 보류 후보만 추가 DB 조회 대상으로 분리"
    name = "DBQuerySelector"
    inputs = [
        DataFrameInput(name="source_table", display_name="Source Table", required=True),
    ]
    outputs = [
        Output(name="query_candidates", display_name="Query Candidates", method="build_candidates"),
    ]
    def build_candidates(self) -> DataFrame:
        result, stats = select_candidates(self.source_table)
        self.status = (
            f"전체 {stats['total']}행 / DB 조회 후보 {stats['selected']}행 / "
            f"판별오류 제외 {stats['invalid']}행 / 메타 누락 제외 {stats['missing_metadata']}행"
        )
        return DataFrame(result)
