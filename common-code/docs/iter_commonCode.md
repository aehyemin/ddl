# Iter1 공통코드 후보 생성

> ZIP을 모두 풀고 저장소 최상위 폴더에서 아래 명령을 실행하세요. Langflow에는 표시된 경로의 파일 내용을 사용하세요. SAPFI 재조회는 통합 재조회에 포함됩니다.

2026-12-22 기준. 각 단계에서 아래에 명시된 날짜의 코드를 사용한다. 터미널 작업에는 Python, pandas, openpyxl을 사용한다. Langflow에서는 각 컴포넌트의 코드를 편집기에 붙여 넣고 빌드한다. 경로는 실행 환경에서 읽고 쓸 수 있는 경로로 바꾼다.

## 이미 DB 조회를 끝냈다면

1. 마지막 조회 또는 재조회가 끝난 폴더에서 manifest.json, profiles.jsonl, excluded.json을 확인한다. 아래 명령의 FLOW1_RESULT를 이 폴더 경로로 바꾼다. DB 재조회는 생략한다.
2. 기존 03 파일은 보관하고 새 폴더에 생성한다. 이전 2시트 파일은 새 Reader에서 받지 않는다.
3. Flow 2에서 Reader 코드를 common-code/iter1/classification/iter1_profile_read_excel.py로 교체한다. 최신 Builder, Runner, Merger 및 판별 지침을 같이 적용한다. 기존 Iter1 Exporter는 그대로 사용한다. 이전 배치와 입력 구성이 달라지므로 새 실행에는 새 체크포인트 폴더를 지정한다.
4. 보고서는 최신 common-code/iter1/reporting/iter1_report.py를 사용한다. 03과 동일한 Flow 1 체크포인트를 지정한다.

```bash
python common-code/iter1/profiling/iter1_profile_to_excel.py "FLOW1_RESULT" --output "ITER1_run/03_ITER1_DB_Profiled.xlsx"
```

| 03 시트 | 분류 기준 | 처리 |
|---|---|---|
| 1. LLM 판별 대상 | 조회 성공, 판별 대상 여부 Y | Flow 2 및 05 보고서 입력 |
| 2. LLM 판별 비대상 | 표본 전체가 SQL NULL 또는 문자열 null, 유효값 중 하나라도 10,000자 이상, VALUE_TOO_LONG, 지정된 문서 예외 | 자동 N 근거 보관 |
| 3. 미존재 및 조회 실패 | 자동 N으로 확정하지 않은 조회 실패 | 오류별 확인 및 필요 시 재조회 |

길이 기준을 변경한 뒤에는 기존 최종 체크포인트로 03을 새 경로에 다시 만든다. 재조회는 필요 없다. 표본에서 개별 유효값 하나라도 10,000자 이상이면 해당 컬럼 전체를 2번으로 보낸다. 조회 상태 SUCCESS는 유지하고 자동 제외 사유에 `VALUE_LENGTH_GTE_10000`을 기록한다. 실행 로그의 `length_excluded`는 이 사유로 제외된 컬럼 수이며 `auto_excluded`에 포함된다. 기존 `VALUE_TOO_LONG`은 별도 사유로 유지한다.

판별 대상 Y는 모델에 보낸다는 뜻이다. 실제 공통코드 여부는 이후에 결정한다. 유효 고유값 1개와 표본 0행은 기존 규칙대로 유지한다. 각 시트의 No를 다시 매기지 않는다. DB 레코드 SHA256은 보고서에서 원본 대조에 사용하고 모델 입력에서 제외한다.

- 1번 행 수 = llm_candidates, 2번 = auto_excluded, 3번 = missing_columns. 헤더를 제외한 세 시트의 합이 전체 조회 대상 수와 같아야 한다.
- cleaned는 1번과 2번의 합이다. unresolved는 1번에 남은 미해결 실패 건수다. 3번에는 미존재 외의 실패도 있을 수 있다.

## 처음부터 시작하는 경우

### 01 취합 및 02 조회 대상 생성

common-code/iter1/preprocessing/iter1_prepare.py와 common-code/iter1/preprocessing/iter1_merge.py를 같은 위치에 둔다. 원본 폴더에서 시작할 때 아래 명령을 실행한다.

```bash
python common-code/iter1/preprocessing/iter1_prepare.py "원본폴더" "수집목록.xlsx" --raw
```

ITER1_prepared 폴더의 01_ITER1_취합.xlsx에서 충돌을 확인한다. 미확정 항목은 검토 후 Schema, Table, Column별 한 행으로 02_취합결과 시트에 반영한다. 검토된 취합본에서 재개할 때 아래 명령을 사용한다.

```bash
python common-code/iter1/preprocessing/iter1_prepare.py "ITER1_prepared/01_ITER1_취합.xlsx" "수집목록.xlsx" --reviewed --output-dir "ITER1_reviewed"
```

수집목록 3번 시트에서 Iteration 1이고 수집대상인 시스템·테이블만 남긴다. 02_ITER1_조회대상.xlsx의 시스템 매핑과 목록 대조 결과를 확인한다.

### Flow 1에서 DB 조회 후 03 생성

| Langflow 코드 | 연결 및 설정 |
|---|---|
| common-code/iter1/profiling/iter1_read_excel.py | 02 파일, Sheet Number 1, Skip Classified OFF. Max Rows 10으로 테스트 후 전체는 0 |
| common-code/iter1/profiling/iter1_db_profiler.py | Reader.Table → Source Table. 사내 DB 연결 설정, Sample Size 100, Query Timeout Seconds 30. Output Directory 지정 후 Saved Profile 실행 |
| common-code/iter1/profiling/iter1_db_retry_profiler.py | 실패 건을 재조회할 때 Profile Directory에 기존 실행 폴더 지정 |

첫 실행은 Resume Directory를 비운다. 중단한 작업은 이전 실행 종료 후 동일 입력과 설정으로 manifest.json이 있는 폴더를 지정해 재개한다. 테스트와 전체 실행은 폴더를 구분한다. 재조회 후에는 최종 병합된 result 폴더를 사용한다. 문서 첫 부분의 변환 명령으로 03을 만든다.

## Flow 2에서 04 판별 결과 생성

| 역할 | 코드 | 설정 |
|---|---|---|
| Reader | common-code/iter1/classification/iter1_profile_read_excel.py | 새 03 파일 절대경로, Max Rows 10으로 테스트 후 전체는 0 |
| Builder | common-code/iter1/classification/iter1_profile_batch_builder.py | Batch Size 20, Trial Count 3 |
| Runner | common-code/shared/components/custom_batch_runner.py | Column Name data, Instruction에 common-code/prompts/iter1_판별지침.md 내용 입력, Concurrency 2, 실제 Model Tag, 실행별 체크포인트 경로 |
| Merger | common-code/iter1/classification/iter1_batch_result_merger.py | Response Column model_response, Input Column data, Index Column batch_index, Index Base 0 |
| Exporter | common-code/iter1/classification/iter1_result_exporter.py | 테스트는 ITER1_test, 전체는 ITER1_run |

연결 순서

1. Reader.Table → Builder.Source Table 및 Merger.Source Table
2. Builder.Table → Runner.Table 및 Merger.Batch Plan
3. Language Model → Runner.Language Model
4. Runner.Table → Merger.Batch Results
5. Merger.Table → Exporter.Source Table

Builder의 자동 제외 배치 건수는 모두 0이어야 한다. 전체 실행 후 04_ITER1_판별결과.xlsx에서 Trial_1, Trial_2, Trial_3 각각의 No 집합과 건수가 03의 1번 시트와 같은지 확인한다. 보류대상과 오류대상은 참고 목록이다. 재판별한 결과는 해당 Trial 시트에 반영한다. 테스트 10건 결과와 전체 03을 섞어 보고서를 만들지 않는다.

### Flow 2 업데이트와 실패 복구

이미 3시트 형식으로 03을 만들었다면 입력 최적화와 재시도 기능을 적용하기 위해 DB를 조회하거나 03을 다시 만들 필요가 없다. 아래 세 컴포넌트의 코드를 교체하고 빌드한 뒤 Runner의 Instruction에 최신 common-code/prompts/iter1_판별지침.md 본문을 붙여 넣는다.

- Builder는 LLM 요청에서 DB 조회 상태를 빼고 JSON 공백을 줄인다. 상위값은 배열로 보낸다. 모든 유효값이 상위값에 잘림 없이 포함된 경우에만 중복 데이터값을 생략한다. 그 외에는 최대 2,000자를 유지한다. 원본과 Merger 입력은 바뀌지 않는다.
- Merger는 Input Column 기본값이 data다. 기존 노드에 text_input이 남아 있으면 data로 바꾼다.
- Runner는 Max Retries 2로 최초 호출 후 5초, 15초를 기다려 최대 두 번 더 호출한다. 연결 오류, 빈 응답, JSON 형식 오류, No 불일치, 판별값 또는 근거 오류가 대상이다. 한 행의 형식이 잘못돼도 배치 전체를 재시도한다. 정상 보류는 유효한 결과다.
- Consecutive Failure Limit 기본값은 10이다. 재시도까지 소진한 배치가 연속으로 한도에 도달하면 신규 배치 투입을 멈추고 실행 중인 건을 저장한 뒤 중단한다. 한도 미만의 실패는 04 오류대상에서 확인한다.
- 장애 해소 후 동일 입력, 지침, Model Tag, Checkpoint Directory로 다시 실행하면 성공한 배치를 재사용하고 실패 및 미완료 배치만 호출한다. 응답 기록은 누적되므로 로그 행 수를 완료 배치 수로 해석하지 않는다. 기존 04가 있으면 Exporter의 Output Directory만 새 폴더로 변경한다.
- 입력이나 지침을 바꾸면 새 체크포인트가 생성된다. 모델 또는 설정을 변경하면 Model Tag에도 반영한다. 기존 버전의 Runner로 새 체크포인트를 열지 않는다.

## 05 판별 보고서와 06 정의 후보 생성

```bash
python common-code/iter1/reporting/iter1_report.py "ITER1_run/03_ITER1_DB_Profiled.xlsx" "ITER1_run/04_ITER1_판별결과.xlsx" --checkpoint-dir "FLOW1_RESULT" --output "ITER1_run/05_ITER1_판별보고서.xlsx"
```

- 05는 03의 첫 시트만 기준으로 3회 판별 결과와 검토 대상을 집계한다. 모델이 N으로 판단한 행은 평가에 포함된다. 사전에 자동 N으로 분리한 행은 포함되지 않는다.
- 06_ITER1_공통코드_정의후보_최빈.xlsx는 같은 폴더에 생성된다. 기본적으로 최빈판별 Y인 컬럼 중 유효한 DB 표본값이 있는 항목을 수록한다.
  - 1번 공통코드_정의후보_요약은 원본 No별 한 행이며 Column 설명과 고유값 개수가 포함된다. 코드는 /로 구분한다. 값에 /가 있으면 큰따옴표로 묶는다. 셀 한도를 넘으면 생략 개수를 표시한다.
  - 2번 공통코드_정의후보_상세는 기존 10열로 코드별 한 행이며 앞자리 0을 포함한 전체 값을 보존한다. 코드그룹명은 Column 설명을 임시 사용하고 코드그룹과 코드명은 후속 검토에서 채운다.
- 이미 같은 이름의 결과가 있으면 새 출력 폴더를 사용한다. 체크포인트와 엑셀, 접속 정보는 내부 실행 환경에만 보관한다.

## Iter0 최신 매핑정의서 기준 재산출

이미 01이 있으면 02부터 실행한다. 매핑정의서에 제외 테이블이 반영되어 있어 추가 필터링은 하지 않는다.

```powershell
python common-code/iter0/preprocessing/iter0_extract.py "매핑정의서" --output "01_ITER0_매핑추출.xlsx"
python common-code/iter0/preprocessing/iter0_prepare.py "01_ITER0_매핑추출.xlsx" --output "02_ITER0_조회대상_분리.xlsx"
```

- 02는 시스템별 테이블과 컬럼 조합으로 중복을 제거한다. 원천스키마 공란은 허용한다. LIMS1과 LIMS2 공통 조합에는 각각 No를 부여한다. 통계에서 공통 조합은 참고 수치이며 전체에 다시 더하지 않는다.
- 검토필요 시트에서 같은 시스템의 속성명 충돌, 타입 및 길이 차이, 스키마 차이를 확인한다. 충돌한 속성명은 조회대상에서 공란으로 둔다.
- 기존 Iter1 Flow 1을 복제하고 common-code/iter1/profiling/iter1_read_excel.py로 02 첫 시트를 읽는다. Skip Classified OFF, 전체 Max Rows 0. 조회는 common-code/iter0/profiling/iter0_db_profiler.py, 실패 재조회는 common-code/iter0/profiling/iter0_db_retry_profiler.py를 사용한다. LIMS1은 LIMS, LIMS2는 LIMS2, EAM·EQUIS·MDM은 각 시스템명과 같은 스키마로 조회한다. Sample Size 100, 새 출력 폴더, 첫 실행 Resume Directory 공란.
- FLOW1_RESULT는 새 실행의 manifest.json과 profiles.jsonl이 있는 폴더로 바꾼다. 재조회 시 최종 result를 사용한다.

```powershell
python common-code/iter1/profiling/iter1_profile_to_excel.py "FLOW1_RESULT" --output "03_ITER0_DB_Profiled.xlsx"
```

기존 Iter1 Flow 2에서 새 03의 첫 시트만 3회 판별한다. 새 체크포인트 폴더를 지정하고 실제 04 결과 파일명을 아래에 넣는다.

```powershell
python common-code/iter0/reporting/iter0_report.py "03_ITER0_DB_Profiled.xlsx" "04_ITER0_판별결과.xlsx" --checkpoint-dir "FLOW1_RESULT" --output "05_ITER0_판별보고서.xlsx" --codes-output "06_ITER0_공통코드후보.xlsx"
```

05 LIMS_비교 시트의 표본 비교는 SQL NULL 및 문자열 null을 뺀 고유값 집합 기준이다. 표본 일치만으로 전체 값이 같다고 판단하지 않는다. 06은 요약과 상세에서 버전을 유지하고 Column 설명을 코드그룹명으로 사용한다. 통합이 필요하면 원본 결과를 보관하고 나중에 별도로 결정한다.

## 과거 방식 참고용 — Iter0 LIMS 단독 통합 (최신 매핑정의서 작업에는 사용하지 않음)


원본 테이블 정의서 2번 시트에서 Iteration 0이고 Schema가 LIMS1.0 또는 LIMS2.0인 행을 모은다. LIMS 전용 매핑정의서 3번 시트는 한글 속성명만 제공한다. 이전 매핑정의서 단독 변환기와 달리 원본이 조회 범위를 정한다.

1. 아래 명령으로 조회 대상을 만든다. 파일명과 경로는 직접 지정할 수 있다. 원본 번호와 구분해야 하면 끝에 `--start-no 10001`처럼 시작 번호를 지정한다.

```powershell
python common-code/iter0/lims/iter0_lims_union.py "원본.xlsx" --output "ITER0_LIMS_RE/02_ITER0_LIMS_통합조회대상.xlsx"
```

2. 통계 시트에서 중복대상 + LIMS1전용 + LIMS2전용 = 전체 조회 대상인지 확인한다. 테이블·컬럼은 앞뒤 공백과 대소문자를 무시한다. 두 버전이 겹치면 LIMS2.0 원본을 우선한다. 원본대조 시트에 선택 이력이 남는다. 원본의 키 누락과 매핑정의서의 키 누락은 별도로 집계한다. 매핑정의서에만 있는 항목은 조회 대상에 추가하지 않는다.
   - 원본만 입력하면 Column 설명을 유지한다. 선택적으로 두 번째 인자에 LIMS 매핑정의서를 넣으면 유일한 한글 속성명을 사용하고 미매핑 및 충돌 명칭은 비워 둔다.
   - 02를 최신 버전으로 다시 생성한다. 공통 및 LIMS2 전용은 LIMS2로, LIMS1 전용은 LIMS로 조회한다. 통계의 스키마별 조회 건수를 확인한다. 03~05는 실제 조회 시스템을 유지한다.
3. 기존 Iter1 Flow 1에서 Sheet Number 1, Skip Classified OFF, Max Rows 0으로 전체 조회한다. 신규 전용 폴더를 사용하고 재조회 시 최종 병합된 결과 폴더를 사용한다. 아래 FLOW1_RESULT는 그 폴더 경로로 교체한다.

```powershell
python common-code/iter1/profiling/iter1_profile_to_excel.py "FLOW1_RESULT" --output "ITER0_LIMS_RE/03_ITER1_DB_Profiled.xlsx"
```

4. 03의 미존재 및 조회 실패 시트를 확인한다. 기존 Flow 2에 이 03을 입력하고 체크포인트는 새 경로, Exporter 출력은 ITER0_LIMS_RE로 지정한다. Trial 3회 후 아래를 실행한다.

```powershell
python common-code/iter1/reporting/iter1_report.py "ITER0_LIMS_RE/03_ITER1_DB_Profiled.xlsx" "ITER0_LIMS_RE/04_ITER1_판별결과.xlsx" --checkpoint-dir "FLOW1_RESULT" --iter0-lims --output "ITER0_LIMS_RE/05_ITER0_LIMS_판별보고서.xlsx" --codes-output "ITER0_LIMS_RE/06_ITER0_LIMS_공통코드후보.xlsx"
```

5. 06의 요약과 상세에서만 시스템을 LIMS로 통일한다. 원본만 사용했다면 코드그룹명은 임시 설명이므로 추후 매핑한다. 두 시트에 Column 설명이 코드그룹명으로 들어간다. 미확정 명칭은 공란이다. 2번 상세 시트에서 헤더를 제외한 A~J열을 기존 Iter0 작업본에 붙여 넣는다. No, 시스템, 테이블, 컬럼, 코드그룹, 코드그룹명, 코드, 코드명, 원천 데이터 타입, 원천 데이터 길이 순서다. 코드의 앞자리 0이 유지되는지 확인한다. 일반 Iter1 실행에서는 --iter0-lims를 생략한다.