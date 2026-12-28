# Iter1 판별 입력과 결과 복구

[상위 폴더](../index.md)

| 항목 | 역할 |
|---|---|
| [iter1_batch_result_merger.py](iter1_batch_result_merger.py) | 배치 응답을 검증하고 원본 번호로 판별 결과를 병합한다. |
| [iter1_profile_batch_builder.py](iter1_profile_batch_builder.py) | 대상 컬럼을 배치와 반복 회차별 요청으로 분리한다. |
| [iter1_profile_read_excel.py](iter1_profile_read_excel.py) | 프로파일 엑셀에서 LLM 판별 대상 시트를 읽는다. |
| [iter1_recover_04.py](iter1_recover_04.py) | 완료된 응답 기록을 이용해 누락 또는 오류 건을 별도 폴더에 복구한다. |
| [iter1_result_exporter.py](iter1_result_exporter.py) | 병합된 판별 결과를 회차별 엑셀 시트로 저장한다. |
