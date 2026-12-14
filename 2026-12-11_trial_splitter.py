# 2026-12-14 개선: Trial별 No 불일치/중복/공란 진단 엑셀 추가. 오류 시 정상 분리 중단.
# 목적: Batch Result Merger 결과를 Trial별 시트로 분리한다.
# 입력: batch_result.xlsx (trial, batch, 검증오류 포함)
# 출력: trials.xlsx (Trial_1~Trial_3), trials_errors.xlsx (판별 오류가 있을 때만)
# 진단: trials_diagnostics.xlsx (Trial 번호/No 불일치, 공란, 중복 발생 시)
# 진단의 누락은 전체 Trial 합집합 기준이며 원본 후보 목록 기준의 실제 누락을 확정하지 않음.
# 사용: python 2026-12-11_trial_splitter.py batch_result.xlsx
# 옵션: --trials 3 --output trials.xlsx
# 주의: 오류 행을 삭제하지 않고 판별값을 공란으로 유지하여 통계에 반영한다.
#       동일 원본의 독립 모델 호출 여부는 Batch Run 설정에서 별도 확인한다.
# 필요 패키지: pandas, openpyxl
import argparse
from pathlib import Path
import pandas as pd

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("source")
    parser.add_argument("--trials", type=int, default=3)
    parser.add_argument("--output", default="trials.xlsx")
    args = parser.parse_args()
    if args.trials < 1:
        raise ValueError("시행 횟수는 1 이상이어야 합니다.")
    source = Path(args.source)
    output = Path(args.output)
    errors_path = output.with_name(output.stem + "_errors.xlsx")
    diagnostics_path = output.with_name(output.stem + "_diagnostics.xlsx")
    df = pd.read_excel(source, dtype=str, keep_default_na=False)
    df.columns = [str(c).strip() for c in df.columns]
    def find(name):
        hits = [c for c in df.columns if "".join(c.split()).casefold() == "".join(name.split()).casefold()]
        if len(hits) != 1:
            raise ValueError(f"컬럼 확인 필요: {name}")
        return hits[0]
    trial, batch, error, no, decision, reason = map(find, ["trial", "batch", "검증오류", "No", "공통코드 여부", "판별근거"])
    if df.empty:
        raise ValueError("입력 데이터 없음")
    if df[trial].str.strip().str.fullmatch(r"[1-9][0-9]*(?:\.0+)?").eq(False).any():
        raise ValueError("잘못된 trial 값")
    df[trial] = df[trial].astype(float).astype(int)
    df[no] = df[no].str.strip()
    expected = set(range(1, args.trials + 1))
    actual = set(df[trial])
    all_trials = sorted(expected | actual)
    groups = {i: df.loc[df[trial] == i].copy() for i in all_trials}
    sets = {i: set(g.loc[g[no].ne(""), no]) for i, g in groups.items()}
    reference = sets[1]
    union = set().union(*sets.values())
    common = set.intersection(*(sets[i] for i in sorted(expected)))
    blank = df[no].eq("")
    duplicate = df[no].ne("") & df.duplicated([trial, no], keep=False)
    mismatch = any(sets[i] != reference for i in expected)
    if actual != expected or blank.any() or duplicate.any() or mismatch:
        if diagnostics_path.exists() or diagnostics_path.resolve() in (source.resolve(), output.resolve(), errors_path.resolve()):
            raise FileExistsError("진단 파일이 이미 존재하거나 경로가 중복됩니다. --output으로 새 경로를 지정하세요.")
        # 원본 엑셀 헤더가 1행이라는 기존 읽기 방식 기준.
        row_col = "진단_엑셀행"
        while row_col in df.columns:
            row_col += "_"
        details = df.copy()
        details.insert(0, row_col, df.index + 2)
        summary = []
        differences = []
        missing_rows = []
        extra_rows = []
        for i in all_trials:
            g = groups[i]
            present = sets[i]
            missing_union = union - present
            missing_ref = reference - present
            extra_ref = present - reference
            dup = g[no].ne("") & g.duplicated([no], keep=False)
            summary.append({
                "Trial": i, "예상 Trial 여부": "Y" if i in expected else "N",
                "실제 존재 여부": "Y" if i in actual else "N",
                "전체 행수": len(g), "고유 No 개수": len(present),
                "No 공란 행수": int(g[no].eq("").sum()),
                "중복 No 종류 수": g.loc[dup, no].nunique(),
                "중복 관련 행수": int(dup.sum()),
                "합집합 대비 누락 No 수": len(missing_union),
                "Trial 1 대비 누락 No 수": len(missing_ref),
                "Trial 1 대비 추가 No 수": len(extra_ref),
            })
            for n in sorted(missing_union):
                observed = sorted(t for t in all_trials if n in sets[t])
                differences.append({"대상 Trial": i, "No": n, "구분": "합집합 대비 누락", "발견 Trial": ", ".join(map(str, observed))})
            for n in sorted(extra_ref):
                differences.append({"대상 Trial": i, "No": n, "구분": "Trial 1 대비 추가", "발견 Trial": ", ".join(str(t) for t in all_trials if n in sets[t])})
            # 누락 대상의 원본 메타는 해당 No가 존재하는 다른 Trial에서 확보.
            for _, r in details.loc[details[no].isin(missing_union)].iterrows():
                missing_rows.append([i, "Trial 1에도 존재" if r[no] in reference else "Trial 1에도 없음", *r.tolist()])
            for _, r in details.loc[details[trial].eq(i) & details[no].isin(extra_ref)].iterrows():
                extra_rows.append([i, *r.tolist()])
        guide = pd.DataFrame([
            ("예상 Trial", ", ".join(map(str, sorted(expected)))),
            ("실제 Trial", ", ".join(map(str, sorted(actual)))),
            ("전체 No 합집합 수", len(union)),
            ("예상 Trial 공통 No 수", len(common)),
            ("해석", "합집합 대비 누락은 다른 시행에 존재하지만 해당 시행에 없는 No. 원본 후보가 없으므로 실제 정답 집합은 확정 불가."),
            ("주의", "모든 시행에서 동시에 누락된 No는 탐지할 수 없음. Trial 1 대비 추가도 잘못된 행이라고 단정할 수 없음."),
            ("행 번호", "진단_엑셀행 계열 컬럼은 입력 파일의 실제 엑셀 행 번호(헤더 1행 기준)."),
            ("처리", "원본 수정 없이 진단만 저장하고 trials.xlsx 생성은 중단."),
        ], columns=["항목", "내용"])
        # 사용자 입력이 Excel 수식으로 해석되지 않도록 문자열 수식 셀을 일반 문자열로 변환.
        def write_sheet(writer, name, frame):
            frame.to_excel(writer, sheet_name=name, index=False)
            ws = writer.sheets[name]
            for row in ws.iter_rows():
                for cell in row:
                    if cell.data_type == "f":
                        cell.data_type = "s"
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
        with pd.ExcelWriter(diagnostics_path, engine="openpyxl") as writer:
            write_sheet(writer, "01_진단안내", guide)
            write_sheet(writer, "02_Trial별요약", pd.DataFrame(summary))
            write_sheet(writer, "03_No차이목록", pd.DataFrame(differences, columns=["대상 Trial", "No", "구분", "발견 Trial"]))
            target_col = "진단_대상Trial"
            while target_col in details.columns:
                target_col += "_"
            basis_col = "진단_비교기준"
            while basis_col in details.columns:
                basis_col += "_"
            write_sheet(writer, "04_누락No_참조행", pd.DataFrame(missing_rows, columns=[target_col, basis_col, *details.columns]))
            write_sheet(writer, "05_추가No_상세", pd.DataFrame(extra_rows, columns=[target_col, *details.columns]))
            write_sheet(writer, "06_중복No_상세", details.loc[duplicate])
            write_sheet(writer, "07_공란No_상세", details.loc[blank])
        print(f"진단 파일 저장: {diagnostics_path}")
        for r in summary:
            print(f"Trial {r['Trial']}: {r['전체 행수']}행 / 고유 No {r['고유 No 개수']} / 누락 {r['합집합 대비 누락 No 수']} / 추가(Trial 1 기준) {r['Trial 1 대비 추가 No 수']} / 중복 관련 행 {r['중복 관련 행수']} / 공란 {r['No 공란 행수']}")
        raise ValueError("Trial 번호 또는 No 집합 불일치/중복/공란: 진단 엑셀을 확인하세요.")
    bad = df[error].str.strip().ne("")
    invalid = ~df[decision].str.strip().isin(["Y", "N", "보류"]) | df[reason].str.strip().eq("")
    df.loc[invalid & ~bad, error] = "판별값 또는 근거 오류"
    bad = df[error].str.strip().ne("")
    errors = df.loc[bad].copy()
    df.loc[bad, [decision, reason]] = ""
    if output.exists() or errors_path.exists() or output.resolve() == source.resolve() or errors_path.resolve() == source.resolve():
        raise FileExistsError("출력 파일이 이미 존재하거나 원본 경로와 동일합니다. --output으로 새 경로를 지정하세요.")
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for i in sorted(expected):
            g = df.loc[df[trial] == i].drop(columns=[trial, batch, error])
            g.to_excel(writer, sheet_name=f"Trial_{i}", index=False)
            ws = writer.sheets[f"Trial_{i}"]
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
    if not errors.empty:
        errors.to_excel(errors_path, index=False)
        print(f"오류 로그: {errors_path} ({len(errors)}행)")
    print(f"저장 완료: {output} / {args.trials}개 시트 / 각 {len(reference)}행 / 오류 {len(errors)}행")

if __name__ == "__main__":
    main()
