# ITER1 실행 순서 (기존 ITER0 별도 보존)

모든 대상 파일과 체크포인트는 승인된 폐쇄망 경로에 저장하세요. 기존 12월 파일은 덮어쓰지 않습니다.

## 1. 전처리: 취합 + 수집제외 + 입력변환

이미 취합된 파일이면:

```bash
python iter1_prepare.py "ITER1_취합.xlsx" "수집목록.xlsx"
```

원본 폴더부터 시작하는 경우:

```bash
python iter1_prepare.py "원본폴더" "수집목록.xlsx" --raw
```

기존 2026-12-21_iter1_merge.py, 2026-12-21_exclude_tables.py도 같은 폴더에 둡니다.
미확정/키오류가 있으면 취합 결과 저장 후 중단합니다. 02_취합결과를 검토·보완한 다음 --raw 없이 --reviewed와 새 --output-dir을 지정합니다. 수집목록 3번 시트의 대상/제외 충돌, 공란 상태 및 키오류도 검토 후 다시 실행해야 합니다. ERP/SAP 목록 표기가 다르면 --erp-as-sap을 명시할 수 있습니다.

출력 폴더 기본 ITER1_prepared: ITER1_수집대상.xlsx, ITER1_수집제외내역.xlsx, ITER1_조회대상.xlsx.

## 2. Flow 1 — 기존 Read Excel -> iter1_db_profiler.py

Read Excel: ITER1_조회대상.xlsx, Sheet Number=1, Skip Classified=Off, Max Rows=10으로 테스트 후 0(전체).
DB Profiler: Sample Size=100, 기존 Connection String, 신규 ITER1 output directory. 기존 체크포인트와 섞지 않습니다.
Resume Directory는 같은 실행 폴더로 지정. 완료 후 실패가 있으면 필요한 경우 iter1_db_retry_profiler.py를 사용해 실패만 재조회하고 결과 result 폴더를 사용합니다.
DB 길이는 SQL Server max_length 기준, nchar/nvarchar는 문자 단위, 나머지는 바이트, -1은 MAX. text/ntext/image에서는 저장 포인터 길이일 수 있습니다.

## 3. DB 결과 엑셀 변환 (DB 재조회 없음)

```bash
python iter1_profile_to_excel.py "Flow1실행폴더"
```

실행폴더에 ITER1_DB_Profiled.xlsx 생성. 1번 조회결과(7열), 2번 Profile(판별용).
SQL NULL + 문자열 null(공백, 대소문자 무시) 100%만 자동 제외. 조회 0행/실패는 유지.
전체 고유값과 빈도는 profiles.jsonl에 보존. Excel 표시값이 길면 일부 생략되지만 실제 정의후보 추출은 전체 체크포인트 사용.
원본 조회 실행폴더를 최종 보고서까지 반드시 보존합니다.

## 4. Flow 2

- iter1_profile_read_excel.py: File Path=ITER1_DB_Profiled.xlsx, Max Rows=10 테스트 후 0.
- Profile Read Excel.Table -> iter1_profile_batch_builder.py.Source Table 및 iter1_batch_result_merger.py.Source Table
- Profile Batch Builder.Table -> 기존 2026-12-16_custom_batch_runner.py.Table 및 Batch Result Merger.Batch Plan
- Language Model -> Custom Batch Runner.Language Model
- Custom Batch Runner.Table -> Batch Result Merger.Batch Results
- Batch Result Merger.Table -> 기존 2026-12-16_result_exporter.py.Source Table

Builder: Batch Size=20(기존 최적값으로 조정 가능), Trial Count=3.
Runner: Column Name=data, Instruction=iter1_판별지침.md 전체, Concurrency=2, Model Tag=실제 모델/설정 식별값, 새 checkpoint directory.
Merger: Response Column=model_response, Input Column=data, Index Column=batch_index, Index Base=0.
자동 제외는 3회 모두 N으로 기록하지만 LLM은 호출하지 않습니다. 결과 export: final_result.xlsx, hold_result.xlsx, error_result.xlsx.

## 5. Trial 분리 + 일관성 보고서 + 최종 10열 후보 (한 명령)

```bash
python iter1_report.py "ITER1_DB_Profiled.xlsx" "final_result.xlsx" --checkpoint-dir "Flow1실행폴더" --output "ITER1_Consistency_Report.xlsx" --codes-output "ITER1_공통코드_정의후보.xlsx"
```

기존 2026-12-11_trial_splitter.py도 같은 폴더에 둡니다. Trial 파일 자동 생성, 오류 파일은 필요한 경우 생성. 결과 오류를 재판별 후 수정한 Trial 파일이 있으면 두 번째 인자를 그 파일로 지정하고 --trials-ready 사용. 동일 출력 파일명 덮어쓰기 금지.
Profile과 checkpoint의 행 해시 일치 확인 후 후보 Y만 전체 유효 고유값을 한 행씩 추출.
정의후보 10열: No, 시스템, 테이블, 컬럼, 코드그룹, 코드그룹명, 코드, 코드명, 원천 데이터 타입, 원천 데이터 길이. 그룹/명칭은 공란. 문자열 NULL은 코드값에서 제외.
