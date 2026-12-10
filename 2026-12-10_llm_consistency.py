# =============================================================================
# LLM 반복 판별 일관성 평가 프로그램 (2026-12-10)
# 목적: 동일 입력에 대한 여러 번의 LLM 판별 결과를 비교하여 일관성을 평가한다.
# 입력: 실행별 결과가 개별 시트에 저장된 xlsx 파일 (2개 시트 이상)
# 필수 컬럼: 시스템명, 테이블명, 컬럼명, 공통코드여부 (Y/N/보류)
# 선택 컬럼: 비고 또는 판별근거
# 비교 기준: 시스템명 + 테이블명 + 컬럼명 복합키
# 주요 기능: 판별값 분포, 완전 일치율, 최빈값 일치율, 실행 간 일치율,
#            Y/N 충돌, 누락·중복·비정상값, Fleiss' Kappa, 판별근거 비교
# 필요 패키지: pandas, openpyxl (인터넷 및 LLM 호출 불필요)
# 실행: python 2026-12-10_llm_consistency.py input.xlsx
# 옵션: --sheets Trial_1 Trial_2 / --header-row 2 / --output report.xlsx
# 출력: LLM_Consistency_Report.xlsx (평가 결과 8개 시트)
# 주의: 기본적으로 전체 시트를 분석한다. 가이드 시트가 있으면 --sheets로 제외한다.
#       원본 파일은 수정하지 않으며 기존 출력 파일을 덮어쓰지 않는다.
#       일관성은 정확도와 다르며, 모든 실행에서 누락된 대상은 검출할 수 없다.
# =============================================================================

"""Evaluate repeated categorical LLM classifications in Excel sheets.

Usage:
    python llm_consistency.py input.xlsx
    python llm_consistency.py input.xlsx --sheets Trial_1 Trial_2 --header-row 2
    python llm_consistency.py input.xlsx --output report.xlsx

Requires pandas and openpyxl. No network or model calls.
"""
import argparse
from collections import Counter
from itertools import combinations
from pathlib import Path
import re

import pandas as pd

KEY = ["시스템명", "테이블명", "컬럼명"]
LABELS = ("Y", "N", "보류")
ALIASES = {
    "시스템명": ("시스템명", "시스템"),
    "테이블명": ("테이블명", "테이블"),
    "컬럼명": ("컬럼명", "컬럼"),
    "공통코드여부": ("공통코드여부",),
    "비고": ("판별근거", "AI판별근거", "비고", "표준화비고"),
}


def normalize(s):
    return re.sub(r"\s+", "", str(s)).casefold()


def load_sheet(book, name, header_row):
    df = pd.read_excel(book, sheet_name=name, header=header_row-1,
                       dtype=str, keep_default_na=False)
    df.columns = [normalize(c) for c in df.columns]
    selected = {}
    for target, aliases in ALIASES.items():
        found = next((normalize(a) for a in aliases if normalize(a) in df.columns), None)
        if found is None:
            if target == "비고":
                selected[target] = pd.Series("", index=df.index)
                continue
            raise ValueError(f"{name}: 필수 컬럼 누락: {target}")
        if list(df.columns).count(found) != 1:
            raise ValueError(f"{name}: 헤더 중복: {found}")
        selected[target] = df[found].str.strip()
    result = pd.DataFrame(selected)
    result["엑셀행"] = df.index + header_row + 1
    result["공통코드여부"] = result["공통코드여부"].str.upper()
    return result


def evaluate(book, sheets, header_row):
    trials, remarks, issues, stats = {}, {}, [], []
    universe = set()
    for name in sheets:
        df = load_sheet(book, name, header_row)
        counts = Counter(df["공통코드여부"])
        good_keys = df[KEY].ne("").all(axis=1)
        duplicated = df.duplicated(KEY, keep=False) & good_keys
        records, reasons = {}, {}
        for idx, row in df.iterrows():
            key = tuple(row[k] for k in KEY)
            label = row["공통코드여부"]
            problems = []
            if not good_keys.loc[idx]:
                problems.append("식별키 공란")
            else:
                universe.add(key)
            if duplicated.loc[idx]:
                problems.append("식별키 중복")
            if label not in LABELS:
                problems.append("판별값 공란" if not label else "잘못된 판별값")
            for problem in problems:
                issues.append({"시트": name, **dict(zip(KEY, key)),
                               "엑셀행": row["엑셀행"], "문제": problem, "값": label})
            if not problems:
                records[key] = label
                reasons[key] = row["비고"]
        trials[name], remarks[name] = records, reasons
        stats.append({"시트": name, "전체행": len(df),
                      **{v: counts[v] for v in LABELS},
                      **{v+" 비율": counts[v]/len(df) if len(df) else None for v in LABELS},
                      "공란": counts[""], "기타": sum(n for v,n in counts.items() if v not in (*LABELS, "")),
                      "중복행": int(duplicated.sum()), "유효판별": len(records)})
    keys = sorted(universe)
    n = len(sheets)
    details = []
    reasons_detail = []
    for key in keys:
        values = [trials[s].get(key) for s in sheets]
        valid = [v for v in values if v is not None]
        counts = Counter(valid)
        complete = len(valid) == n
        top = max(counts.values(), default=0)
        modes = [v for v in LABELS if top and counts[v] == top]
        conflict = len(counts) > 1
        row = {**dict(zip(KEY,key)), **{f"판별:{s}": v or "미확인" for s,v in zip(sheets,values)},
               **{v+" 횟수": counts[v] for v in LABELS},
               "유효실행수": len(valid), "미확인수": n-len(valid),
               "최빈판별": "/".join(modes), "최빈값동률": len(modes)>1,
               "유효판별일치율": top/len(valid) if valid else None,
               "전체실행기준일치율": top/n,
               "완전일치": complete and len(counts)==1,
               "불일치": conflict, "Y-N 충돌": counts["Y"]>0 and counts["N"]>0,
               "검토필요": conflict or not complete}
        details.append(row)
        if row["검토필요"]:
            for s in sheets:
                reasons_detail.append({**dict(zip(KEY,key)), "시트": s,
                    "판별": trials[s].get(key, "미확인"), "비고": remarks[s].get(key,"")})
        for s,v in zip(sheets,values):
            if v is None:
                issues.append({"시트":s, **dict(zip(KEY,key)), "문제":"유효판별 누락(미반환/중복/비정상 포함)"})
    pair_rows = []
    matrix = pd.DataFrame(index=sheets, columns=sheets, dtype=float)
    for s in sheets:
        if trials[s]:
            matrix.loc[s,s] = 1.0
    for a,b in combinations(sheets,2):
        common = trials[a].keys() & trials[b].keys()
        matches = sum(trials[a][k]==trials[b][k] for k in common)
        agreement = matches/len(common) if common else None
        matrix.loc[a,b] = matrix.loc[b,a] = agreement
        pair_rows.append({"실행A":a,"실행B":b,"공통유효대상":len(common),"일치수":matches,
                          "불일치수":len(common)-matches,"일치율":agreement,
                          "전체대상대비일치율":matches/len(keys) if keys else None})
    # Fleiss kappa: every included item must have all n valid ratings.
    complete_rows = [r for r in details if r["유효실행수"] == n]
    kappa = None
    if complete_rows:
        m = len(complete_rows)
        observed = sum(sum(r[v+" 횟수"]*(r[v+" 횟수"]-1) for v in LABELS)
                       /(n*(n-1)) for r in complete_rows)/m
        expected = sum((sum(r[v+" 횟수"] for r in complete_rows)/(m*n))**2 for v in LABELS)
        if expected < 1:
            kappa = (observed-expected)/(1-expected)
    pair_valid = [r["일치율"] for r in pair_rows if r["일치율"] is not None]
    summary = {
        "실행수":n, "관측대상수":len(keys), "전체실행유효대상수":len(complete_rows),
        "완전일치수":sum(r["완전일치"] for r in details),
        "완전일치율(관측대상기준)":sum(r["완전일치"] for r in details)/len(keys) if keys else None,
        "평균최빈값일치율(전체실행기준)":sum(r["전체실행기준일치율"] for r in details)/len(keys) if keys else None,
        "평균실행쌍일치율(공통유효대상기준)":sum(pair_valid)/len(pair_valid) if pair_valid else None,
        "불일치대상수":sum(r["불일치"] for r in details),
        "Y-N 충돌수":sum(r["Y-N 충돌"] for r in details),
        "유효판별누락률(관측대상기준)":sum(r["미확인수"] for r in details)/(len(keys)*n) if keys else None,
        "Fleiss Kappa":kappa, "Kappa 평가대상수":len(complete_rows),
    }
    return {
        "01_평가요약":pd.DataFrame(list(summary.items()),columns=["지표","값"]),
        "02_실행별통계":pd.DataFrame(stats),
        "03_컬럼별비교":pd.DataFrame(details),
        "04_검토필요컬럼":pd.DataFrame([r for r in details if r["검토필요"]],
                                     columns=list(details[0]) if details else KEY),
        "05_실행간일치도":matrix.rename_axis("실행").reset_index(),
        "06_판별근거비교":pd.DataFrame(reasons_detail,columns=KEY+["시트","판별","비고"]),
        "07_데이터검증":pd.DataFrame(issues,columns=["시트"]+KEY+["엑셀행","문제","값"]),
        "08_실행쌍상세":pd.DataFrame(pair_rows),
    }


def export(report, path):
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        for name, df in report.items():
            df.to_excel(writer, sheet_name=name, index=False)
            ws = writer.sheets[name]
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for cell in ws[1]:
                cell.font = cell.font.copy(bold=True)
            for col in ws.columns:
                width = min(55, max(12, max(len(str(c.value or "")) for c in col)+3))
                ws.column_dimensions[col[0].column_letter].width = width
                header = str(col[0].value or "")
                if "일치율" in header or "비율" in header or name=="05_실행간일치도" and header!="실행":
                    for c in col[1:]:
                        c.number_format = "0.0%"
            if name=="01_평가요약":
                for row in ws.iter_rows(min_row=2):
                    if "일치율" in str(row[0].value) or "누락률" in str(row[0].value):
                        row[1].number_format="0.0%"


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path)
    parser.add_argument("--output", type=Path, default=Path("LLM_Consistency_Report.xlsx"))
    parser.add_argument("--sheets", nargs="+", help="평가 시트 이름 (미지정 시 전체)")
    parser.add_argument("--header-row", type=int, default=1, help="엑셀 헤더 행 번호(1부터 시작)")
    args = parser.parse_args()
    if args.header_row < 1:
        parser.error("header-row must be >= 1")
    if args.input.resolve()==args.output.resolve():
        parser.error("입력 파일과 출력 파일은 달라야 합니다.")
    if args.output.exists():
        parser.error("출력 파일이 이미 존재합니다. 다른 파일명을 지정하세요.")
    with pd.ExcelFile(args.input, engine="openpyxl") as book:
        sheets = args.sheets or book.sheet_names
        if len(set(sheets)) != len(sheets) or len(sheets)<2:
            parser.error("서로 다른 평가 시트가 2개 이상 필요합니다.")
        report = evaluate(book, sheets, args.header_row)
    export(report,args.output)
    print(f"Report saved: {args.output}")


if __name__ == "__main__":
    main()
