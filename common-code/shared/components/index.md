# 공용 Langflow 컴포넌트

[상위 폴더](../index.md)

| 항목 | 역할 |
|---|---|
| [batch_builder.py](batch_builder.py) | 일반 후보 테이블을 배치와 반복 회차로 나눈다. |
| [batch_result_merger.py](batch_result_merger.py) | 일반 후보의 배치 응답을 검증하고 원본과 합친다. |
| [custom_batch_runner.py](custom_batch_runner.py) | 두 차수에서 배치 요청을 실행하고 검증에 실패한 응답을 건별 복구한다. |
| [db_query_agent.py](db_query_agent.py) | 보류 후보를 대상으로 제한된 SQL 조회와 재판별을 수행한다. |
| [db_query_benchmark.py](db_query_benchmark.py) | MSSQL 표본 조회에서 DISTINCT와 GROUP BY의 성능을 비교한다. |
| [db_query_selector.py](db_query_selector.py) | 배치 결과에서 추가 DB 조회가 필요한 후보만 선택한다. |
| [json_to_table.py](json_to_table.py) | 단일 모델의 JSON 배열을 검증하고 원본 번호로 테이블에 병합한다. |
| [read_excel.py](read_excel.py) | 지정한 엑셀 시트에서 미판별 후보를 읽어 Langflow에 전달한다. |
