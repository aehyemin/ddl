# ITER1 — 번호순 엑셀 6개, 실행 4단계

기존 ITER0 파일은 그대로 사용합니다. 신규 ITER1 컴포넌트만 교체하세요.
같은 결과 폴더(예: ITER1_prepared)에 번호순 저장하려면 아래 경로를 그대로 활용하세요.

## 1. 취합 및 조회대상 준비

이미 취합한 파일은 01_ITER1_취합.xlsx로 이름을 지정합니다.
미확정 후보는 03_충돌검토에서 확인하여 02_취합결과에 Schema+Table+Column당 한 행씩 추가합니다.
검토용 열은 복사하지 않습니다. 미확정이 있었다면 검토 완료 후 --reviewed를 지정합니다.

```bash
python iter1_prepare.py "01_ITER1_취합.xlsx" "수집목록.xlsx" --reviewed
```

원본 폴더부터 시작하는 경우:

```bash
python iter1_prepare.py "원본폴더" "수집목록.xlsx" --raw
```

--raw 사용 시 기존 2026-12-21_iter1_merge.py를 같은 폴더에 둡니다. 별도 제외 스크립트는 필요 없습니다.
미확정/키오류가 있는 취합 결과는 검토 완료 전 중단. 수집목록 3번 시트의 Iteration=1 및 수집대상=대상인 시스템+테이블만 유지. 그 외 입력 테이블은 모두 제거. 수집목록의 같은 Iteration 1 키에 대상과 다른 비공란 상태가 충돌하거나 키오류 발생 시 02 파일의 검토중단 및 감사 시트를 확인하고 원인 수정 후 새 출력폴더 사용. 비교용 별칭은 SAP/ERP, ESH/SHE Portal, LAS, LIMS_1.0/LIMS1.0, LIMS_2.0/LIMS2.0, MES, MX, SCP, SFDC/CRM에 적용됩니다. CRMS는 SFDC/CRM과 별개입니다. 원본 Schema는 유지합니다. 공통 LIMS는 LIMS1.0/LIMS2.0과 별개이며, LIMS 목록의 제외 판정은 다른 두 버전에 전파하지 않습니다. 기타 미확정 별칭은 확인 후 --system-map "목록시스템=취합시스템" 옵션 사용. 09_시스템매핑 및 08_대상목록대조에서 미일치 검토 후 Flow 1을 실행합니다.
출력: 02_ITER1_조회대상.xlsx (첫 시트 조회대상 7개 열, 뒤에 수집대상 메타 및 수집제외 내역·통계).
--raw 실행 시 01_ITER1_취합.xlsx도 같이 생성.

## 2. Flow 1 — DB 조회와 엑셀 변환

1. Langflow에서 빈 Flow를 만들고 Custom Component 두 개를 추가합니다. 각각 코드 편집기에서 기존 내용을 전체 교체하고 빌드합니다.
2. 첫 번째는 2026-12-21_iter1_read_excel.py (ITER1 Read Excel), 두 번째는 2026-12-21_iter1_db_profiler.py (DB Profiler)입니다. 기존 ITER0 DB Profiler가 있다면 코드를 교체합니다. Profile Read Excel은 Flow 2 전용입니다.
3. ITER1 Read Excel의 Table 출력을 DB Profiler의 Source Table 입력에 연결합니다. DB Profiler에서 Saved Profile을 실행하면 됩니다. LLM과 Excel Writer는 연결하지 않습니다.
4. Excel File에 02_ITER1_조회대상.xlsx를 업로드합니다. Sheet Number 1 (조회대상), Skip Classified OFF, Max Rows 10으로 테스트합니다. 전체 실행은 Max Rows 0입니다.
5. DB Connection String은 기존 연결값, Sample Size 100, Query Timeout Seconds 30으로 설정합니다. Output Directory는 Langflow 실행 환경에서 쓰기 가능한 폴더를 지정하고 테스트와 전체 실행 폴더를 구분합니다. 최초 실행은 Resume Directory 공란입니다.
6. Saved Profile에서 전체, 성공, 실패, 식별키 공란 제외를 확인합니다. 10행 테스트는 앞 10행만 검증합니다. DB 조회 시 LIMS_1.0은 LIMS, LIMS_2.0은 LIMS2로 변환하며 원본 시스템명은 유지합니다.
7. 중단 후 이전 작업이 종료된 경우 같은 입력과 설정으로 Resume Directory에 manifest.json이 있는 실제 실행폴더를 지정합니다. 조회 실패 건은 별도 Custom Component인 2026-12-21_iter1_db_retry_profiler.py (DB Retry Profiler)에서 Profile Directory에 실행폴더를 지정하여 재시도합니다. 재시도한 경우 이후 단계에서 result 폴더를 사용합니다.
8. 전체 실행이 끝나면 다음 명령을 터미널에서 실행합니다. Flow1실행폴더는 profiles.jsonl이 들어 있는 실제 경로로 교체합니다.

```bash
python 2026-12-21_iter1_profile_to_excel.py "Flow1실행폴더" --output "ITER1_prepared/03_ITER1_DB_Profiled.xlsx"
```

1번 조회결과(사람 확인용 7열), 2번 Profile(판별용). SQL NULL + 문자열 NULL 100%는 자동 제외, 조회 실패/0행 유지. 전체 고유값 및 빈도는 profiles.jsonl에 보존. 체크포인트 폴더 삭제 금지.

## 3. Flow 2 — 통합 판별 결과

- iter1_profile_read_excel.py (03 파일 경로, Max Rows=10 테스트 후 0)
- iter1_profile_batch_builder.py (Batch Size=20 또는 기존 최적값, Trial Count=3)
- 기존 2026-12-16_custom_batch_runner.py (Column Name=data, Instruction=iter1_판별지침.md, Concurrency=2, Model Tag 실제 모델, 신규 checkpoint directory)
- iter1_batch_result_merger.py (Response Column=model_response, Input Column=data, Index Column=batch_index, Index Base=0)
- 신규 iter1_result_exporter.py (Output Directory=ITER1_prepared)

연결: Reader.Table -> Builder.Source Table 및 Merger.Source Table; Builder.Table -> Runner.Table 및 Merger.Batch Plan; Language Model -> Runner.Language Model; Runner.Table -> Merger.Batch Results; Merger.Table -> Exporter.Source Table.
NULL 100%는 LLM 호출 없이 N으로 3회 기록.
출력: 04_ITER1_판별결과.xlsx (Trial_1/2/3, 보류대상, 오류대상). Trial 분리 스크립트 불필요.
오류 재판별 후 Trial 시트의 해당 행을 수정해야 보고서에 반영됨. 보류/오류 시트는 최초 실행 당시 참고 목록.

## 4. 보고서 + 최종 후보

```bash
python iter1_report.py "ITER1_prepared/03_ITER1_DB_Profiled.xlsx" "ITER1_prepared/04_ITER1_판별결과.xlsx" --checkpoint-dir "Flow1실행폴더" --output "ITER1_prepared/05_ITER1_판별보고서.xlsx"
```

자동 생성: 05_ITER1_판별보고서.xlsx, 06_ITER1_공통코드_정의후보.xlsx.
판별 보고서는 Trial 3개 시트만 읽으며 보류/오류 시트를 중복 평가하지 않음.
최종 10열: No, 시스템, 테이블, 컬럼, 코드그룹, 코드그룹명, 코드, 코드명, 원천 데이터 타입, 원천 데이터 길이. Y 대상만 유효 DB 고유값별 행 분리, NULL 값 제외, 그룹/명칭 공란. 코드 조회 재실행 불필요.
파일 덮어쓰기 금지. 새 실행 시 다른 결과 폴더를 사용하거나 기존 파일을 안전한 곳에 보관합니다.
