# LIMS 버전 비교와 선택적 통합

[상위 폴더](../INDEX.MD)

| 항목 | 역할 |
|---|---|
| [iter0_lims_diff.py](iter0_lims_diff.py) | Iter0 원본에서 LIMS 버전별 전용 테이블과 컬럼을 찾는다. |
| [iter0_lims_prepare.py](iter0_lims_prepare.py) | 매핑정의서의 LIMS 키를 Iter1 조회 입력 형식으로 변환한다. |
| [iter0_lims_reconcile.py](iter0_lims_reconcile.py) | 보정된 결과에서 LIMS 공통 키는 LIMS2를 택하고 LIMS1 전용 키는 유지한다. |
| [iter0_lims_union.py](iter0_lims_union.py) | LIMS 두 버전의 조회 대상을 합치고 선택적으로 매핑 정보를 보강한다. |
| [lims_compare.py](lims_compare.py) | LIMS 조회 대상과 매핑정의서를 제외 규칙 적용 전후로 비교한다. |
