# 점검과 복구 도구

[상위 폴더](../index.md)

| 항목 | 역할 |
|---|---|
| [check_errors.py](check_errors.py) | 프로파일 엑셀에서 DB 조회 실패 원인을 집계한다. |
| [checkpoint_check.py](checkpoint_check.py) | DB 조회 체크포인트의 순번 이상을 읽기 전용으로 점검한다. |
| [checkpoint_recover.py](checkpoint_recover.py) | 중복된 DB 조회 체크포인트를 DB 접속 없이 복구한다. |
| [code_candidate_metadata.py](code_candidate_metadata.py) | 기존 후보 엑셀에 원천 컬럼의 데이터 타입과 선언 길이를 보강한다. |
| [llm_consistency.py](llm_consistency.py) | 원본 후보 목록과 반복 판별 결과의 일관성을 평가한다. |
| [preprocess.py](preprocess.py) | 작업 폴더의 exclude_list.md를 이용해 공통 마스터 테이블을 제외한다. |
| [trial_splitter.py](trial_splitter.py) | 판별 번호 중복과 누락을 점검하고 결과를 회차별로 나눈다. |
