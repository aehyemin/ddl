# Iter1 조회와 프로파일 엑셀 생성

[상위 폴더](../index.md)

| 항목 | 역할 |
|---|---|
| [iter1_db_profiler.py](iter1_db_profiler.py) | MSSQL에서 컬럼별 표본값을 수집하고 진행 상태를 저장한다. |
| [iter1_db_retry_profiler.py](iter1_db_retry_profiler.py) | 실패 건을 재조회하고 SAPFI 경로 및 SRM 예외를 한 번에 처리한다. |
| [iter1_profile_to_excel.py](iter1_profile_to_excel.py) | 체크포인트를 판별 대상·비대상·조회 실패 시트로 변환한다. |
| [iter1_read_excel.py](iter1_read_excel.py) | 조회 대상 시트를 읽어 Flow 1의 DB 조회 입력으로 전달한다. |
