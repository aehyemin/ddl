# 일반 프로파일 기반 판별 도구

[상위 폴더](../index.md)

| 항목 | 역할 |
|---|---|
| [db_profiler.py](db_profiler.py) | 일반 후보의 MSSQL 표본을 조회하고 진행 상태를 기록한다. |
| [db_retry_profiler.py](db_retry_profiler.py) | 복구한 체크포인트의 조회 실패 건만 진단하고 재시도한다. |
| [profile_batch_builder.py](profile_batch_builder.py) | 일반 프로파일 입력을 반복 판별 배치로 나눈다. |
| [profile_consistency.py](profile_consistency.py) | 일반 프로파일과 반복 판별 결과에서 일관성과 정의 후보를 계산한다. |
| [profile_read_excel.py](profile_read_excel.py) | 일반 프로파일 엑셀을 Flow 2에 불러온다. |
| [profile_to_excel.py](profile_to_excel.py) | 일반 프로파일 체크포인트를 엑셀로 변환한다. |
| [result_exporter.py](result_exporter.py) | 일반 배치 병합 결과를 엑셀로 내보낸다. |
