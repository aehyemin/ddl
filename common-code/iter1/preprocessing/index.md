# Iter1 대상 선정과 원본 취합

[상위 폴더](../index.md)

| 항목 | 역할 |
|---|---|
| [exclude_tables.py](exclude_tables.py) | 시스템과 테이블 키를 기준으로 엑셀에서 제외 대상을 걸러낸다. |
| [iter1_add_pending.py](iter1_add_pending.py) | 지정한 원본에서 미확정 16건을 찾아 기존 조회 파일을 백업한 뒤 추가한다. |
| [iter1_merge.py](iter1_merge.py) | 원본 엑셀을 병합하고 중복 및 충돌 검토 시트를 만든다. |
| [iter1_merge_diagnose.py](iter1_merge_diagnose.py) | 원본 병합을 재현해 특정 테이블이 누락된 원인을 추적한다. |
| [iter1_prepare.py](iter1_prepare.py) | 취합본 또는 원본 폴더에 수집 기준을 적용해 Flow 1 입력을 만든다. |
| [iter1_targets.py](iter1_targets.py) | 마스터와 원천 정의서에서 차수별 합집합을 구하고 제외 테이블을 뺀다. |
| [phase1_table_check.py](phase1_table_check.py) | 취합 결과를 Phase 1 테이블 목록과 대조한다. |
| [source_color_check.py](source_color_check.py) | 원본 시트에서 전체 또는 일부가 회색인 행을 점검한다. |
| [source_merge.py](source_merge.py) | 원본 전체 차수를 취합하고 회색 제외 규칙을 반영해 조회 대상을 만든다. |
