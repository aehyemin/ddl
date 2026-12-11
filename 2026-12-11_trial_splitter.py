# 목적: Batch Result Merger 결과를 Trial별 시트로 분리한다.
# 입력: batch_result.xlsx (trial, batch, 검증오류 포함)
# 출력: trials.xlsx (Trial_1~Trial_3), trial_errors.xlsx (오류가 있을 때만)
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
    if set(df[trial]) != expected:
        raise ValueError(f"시행 번호 불일치: 실제 {sorted(set(df[trial]))}, 예상 {sorted(expected)}")
    if df[no].eq("").any() or df.duplicated([trial, no]).any():
        raise ValueError("No 공란 또는 동일 Trial 내 No 중복")
    groups = {i: df.loc[df[trial] == i].copy() for i in sorted(expected)}
    reference = set(groups[1][no])
    if any(set(g[no]) != reference for g in groups.values()):
        raise ValueError("Trial별 No 집합 불일치")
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
