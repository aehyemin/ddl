# Iter0 DB 조회와 오류 보정

[상위 폴더](../index.md)

| 항목 | 역할 |
|---|---|
| [iter0_correction.py](iter0_correction.py) | 재조회 결과의 예외를 보정하고 처리 건수를 검증한다. |
| [iter0_db_profiler.py](iter0_db_profiler.py) | 원천 컬럼의 표본값과 조회 상태를 체크포인트에 기록한다. |
| [iter0_db_retry_profiler.py](iter0_db_retry_profiler.py) | 실패한 Iter0 조회를 다시 실행하고 결과를 합친다. |
