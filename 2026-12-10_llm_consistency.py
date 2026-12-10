# =============================================================================
# LLM 반복 판별 일관성 평가 프로그램 (2026-12-10)
# 목적: 원본 후보 목록을 기준으로 여러 LLM 실행 결과를 비교하고 수동 검토를 지원.
# 입력 1: candidates.xlsx (기본 두 번째 시트, 원본 메타데이터 및 실제 데이터값)
# 입력 2: trials.xlsx (각 시트에 한 번의 LLM 판별 결과)
# 필수 식별 컬럼: 시스템/시스템명, 테이블/테이블명, 컬럼/컬럼명
# Trial 필수 컬럼: 공통코드 여부(또는 공통코드여부), 선택: 판별근거/비고
# No는 원본에 있는 경우 그대로 보존한다. 비교는 위 3개 식별 컬럼으로 수행.
# 헤더: 기본 자동 감지(상위 30행), 필요하면 행 번호를 직접 지정한다.
# 실행: python 2026-12-10_llm_consistency.py candidates.xlsx trials.xlsx
# 옵션: --source-sheet 2 --source-header-row 3 --trial-header-row 1
#       --sheets Trial_1 Trial_2 Trial_3 Trial_4 Trial_5 --output report.xlsx
# 필요 패키지: pandas, openpyxl. 인터넷/LLM 호출 불필요.
# 출력: LLM_Consistency_Report.xlsx (평가요약, 전체판별결과, 검토필요대상, 수동검토)
# 주의: 원본 및 Trial 파일은 수정하지 않는다. 기존 출력 파일도 덮어쓰지 않는다.
#       원본 식별키가 중복되거나 비어 있으면 오류로 중단한다.
#       원본에 없는 Trial 행은 검토 대상에 기록하되 평가 분모에 포함하지 않는다.
#       AI 권고판별은 유효 판별의 최빈값(동률/유효값 없음은 보류)이다.
#       수동검토 시트의 공통코드 여부에는 권고값을 미리 채운다.
#       담당자 판별은 공란이며, 일관성과 정확도는 별도로 검증해야 한다.
# =============================================================================

import argparse
import re
from collections import Counter, defaultdict
from itertools import combinations
from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

KEY = ["시스템명", "테이블명", "컬럼명"]
LABELS = ("Y", "N", "보류")
ALIASES = {
    "시스템명": ("시스템명", "시스템"),
    "테이블명": ("테이블명", "테이블"),
    "컬럼명": ("컬럼명", "컬럼"),
    "공통코드 여부": ("공통코드여부",),
    "판별근거": ("판별근거", "AI판별근거", "비고", "표준화비고"),
}


def norm_header(value):
    return re.sub(r"\s+", "", str(value)).casefold()


def header_map(values, required, sheet):
    names = [norm_header(v) for v in values]
    mapping = {}
    for field in required:
        hits = [i for i, v in enumerate(names)
                if v in {norm_header(a) for a in ALIASES[field]}]
        if len(hits) != 1:
            raise ValueError(f"{sheet}: {field} 헤더가 없거나 중복됨")
        mapping[field] = hits[0]
    return mapping


def read_table(book, sheet, header_row, required):
    # 명시적 행 번호는 1부터 시작. 자동 탐색은 최대 30행.
    if header_row is None:
        preview = pd.read_excel(book, sheet_name=sheet, header=None,
                                nrows=30, dtype=str, keep_default_na=False)
        candidates = []
        for i, row in preview.iterrows():
            try:
                header_map(row.tolist(), required, sheet)
                candidates.append(i + 1)
            except ValueError:
                pass
        if not candidates:
            raise ValueError(f"{sheet}: 헤더 자동 감지 실패. 행 번호를 지정하세요.")
        header_row = candidates[0]
    raw = pd.read_excel(book, sheet_name=sheet, header=None,
                        skiprows=header_row - 1, dtype=str,
                        keep_default_na=False)
    if raw.empty:
        raise ValueError(f"{sheet}: 헤더 또는 데이터 없음")
    headers = [str(x).strip() for x in raw.iloc[0].tolist()]
    mapping = header_map(headers, required, sheet)
    df = raw.iloc[1:].copy().reset_index(drop=True)
    # 완전히 빈 행만 제외하고 실제 엑셀 행 번호는 유지.
    row_numbers = pd.Series(df.index + header_row + 1, index=df.index)
    keep = df.apply(lambda col: col.str.strip().ne("")).any(axis=1)
    df = df.loc[keep].copy()
    return df, headers, mapping, row_numbers, header_row


def make_key(row, mapping):
    # 원본 명칭은 보존하며 비교 시 앞뒤 공백만 제거.
    return tuple(str(row.iloc[mapping[k]]).strip() for k in KEY)


def read_source(book, sheet, header_row):
    df, headers, mapping, rownums, used_header = read_table(
        book, sheet, header_row, KEY)
    # 원본의 실제 데이터값, No, 표준한글컬럼명 등 모든 이름 있는 열 보존.
    # 원본 식별 컬럼의 이름은 통일하여 Trial과 비교한다.
    reverse = {v: k for k, v in mapping.items()}
    cols = {}
    for i, h in enumerate(headers):
        if not h:
            if df.iloc[:, i].str.strip().ne("").any():
                h = f"원본_이름없는열_{i + 1}"
            else:
                continue
        h = reverse.get(i, h)
        if h in cols:
            raise ValueError(f"원본 헤더 중복: {h}")
        cols[h] = i
    source = {}
    for idx, row in df.iterrows():
        key = make_key(row, mapping)
        if not all(key):
            raise ValueError(f"원본 {rownums.loc[idx]}행: 식별키 공란")
        if key in source:
            raise ValueError(f"원본 {rownums.loc[idx]}행: 식별키 중복: {key}")
        source[key] = {h: row.iloc[i] for h, i in cols.items()}
    if not source:
        raise ValueError("원본 후보 데이터가 없습니다.")
    return source, list(cols), used_header


def read_trial(book, sheet, header_row, source):
    df, headers, mapping, rownums, used_header = read_table(
        book, sheet, header_row, KEY + ["공통코드 여부"])
    names = [norm_header(h) for h in headers]
    reason_idx = next((names.index(norm_header(a))
                       for a in ALIASES["판별근거"]
                       if norm_header(a) in names), None)
    grouped = defaultdict(list)
    extras = []
    counts = Counter()
    for idx, row in df.iterrows():
        key = make_key(row, mapping)
        label = str(row.iloc[mapping["공통코드 여부"]]).strip().upper()
        reason = str(row.iloc[reason_idx]) if reason_idx is not None else ""
        entry = {"판별": label, "근거": reason, "엑셀행": int(rownums.loc[idx])}
        counts[label] += 1
        if not all(key) or key not in source:
            issue = "식별키 공란" if not all(key) else "원본에 없는 대상"
            extras.append({**dict(zip(KEY, key)), "검토사유": issue,
                           "문제실행": sheet, "Trial 엑셀행": entry["엑셀행"],
                           "반환값": label, "반환근거": reason})
        else:
            grouped[key].append(entry)
    valid = {}
    invalid = {}
    for key in source:
        items = grouped.get(key, [])
        if not items:
            invalid[key] = "누락"
        elif len(items) > 1:
            invalid[key] = "중복"
        elif items[0]["판별"] not in LABELS:
            invalid[key] = "공란" if not items[0]["판별"] else "비정상값"
        else:
            valid[key] = items[0]
    stat = {"실행": sheet, "반환행수": len(df), "원본대상수": len(source),
            **{v: sum(e["판별"] == v for e in valid.values()) for v in LABELS},
            **{v + " 비율": sum(e["판별"] == v for e in valid.values()) / len(source)
               for v in LABELS},
            "유효판별수": len(valid),
            "유효판별률": len(valid) / len(source),
            **{v: sum(x == v for x in invalid.values())
               for v in ("누락", "중복", "공란", "비정상값")},
            "원본외/키공란 행수": len(extras), "헤더행": used_header}
    return valid, invalid, grouped, extras, stat


def evaluate(source, source_cols, sheets, trials, invalids, groups, extras):
    n = len(sheets)
    m = len(source)
    details, review, manual = [], [], []
    complete_counts = []
    for key, metadata in source.items():
        values = [trials[s][key]["판별"] if key in trials[s] else None for s in sheets]
        counts = Counter(v for v in values if v is not None)
        valid_n = sum(counts.values())
        top = max(counts.values(), default=0)
        modes = [v for v in LABELS if top and counts[v] == top]
        conflict = len(counts) > 1
        complete = valid_n == n
        full_agreement = complete and len(counts) == 1
        yn_conflict = counts["Y"] > 0 and counts["N"] > 0
        if complete:
            complete_counts.append(counts)

        # 권고값: 유효 판별의 최빈값. 동률 또는 유효 판별 없음은 보류.
        # 누락/오류 및 Y/N 충돌은 별도 검토사유로 유지한다.
        recommendation = modes[0] if len(modes) == 1 else "보류"
        issues = []
        if conflict:
            issues.append("Y/N 충돌" if yn_conflict else "판별 불일치")
        if len(modes) > 1:
            issues.append("최빈값 동률")
        for s in sheets:
            if key in invalids[s]:
                issues.append(f"{s}: {invalids[s][key]}")
        if recommendation == "보류" and not issues:
            issues.append("보류 판별 검토")
        row = dict(metadata)
        for s, value in zip(sheets, values):
            row[f"판별:{s}"] = value if value is not None else invalids[s][key]
        row.update({v + " 횟수": counts[v] for v in LABELS})
        row.update({"유효실행수": valid_n, "미확인수": n - valid_n,
                    "최빈값": "/".join(modes), "AI 권고판별": recommendation,
                    "일치율(전체실행)": top / n,
                    "일치율(유효실행)": top / valid_n if valid_n else None,
                    "완전일치": full_agreement, "판별불일치": conflict,
                    "Y/N 충돌": yn_conflict, "검토사유": "; ".join(issues)})
        reasons = {}
        for s in sheets:
            items = groups[s].get(key, [])
            reasons[f"판별근거:{s}"] = "\n".join(
                (f"[행 {e['엑셀행']}, 값 {e['판별']}] " if len(items) > 1 or key in invalids[s] else "")
                + e["근거"] for e in items)
        details.append(row)
        if issues:
            review.append({**row, **reasons, "문제실행": "",
                           "Trial 엑셀행": "", "반환값": "", "반환근거": ""})
        # 근거는 실제 실행에서 복사하며 요약·생성하지 않는다.
        # 권고판별과 같은 값이 없으면 임의 근거를 붙이지 않는다.
        chosen = next((trials[s][key]["근거"] for s in sheets
                       if key in trials[s] and trials[s][key]["판별"] == recommendation
                       and trials[s][key]["근거"].strip()), "")
        # 수동검토 시트의 원본 공통코드 여부 컬럼에 AI 권고값을 미리 채운다.
        # 담당자 판별은 독립적인 수동 검토를 위해 공란으로 유지한다.
        manual_metadata = dict(metadata)
        decision_headers = [h for h in manual_metadata
                            if norm_header(h) == norm_header("공통코드 여부")]
        if not decision_headers:
            decision_headers = ["공통코드 여부"]
        for h in decision_headers:
            manual_metadata[h] = recommendation
        manual.append({**manual_metadata, "AI 권고판별": recommendation,
                       "일치율(전체실행)": top / n, "최빈값": "/".join(modes),
                       "검토사유": "; ".join(issues), "판별근거(대표)": chosen,
                       **{f"판별:{s}": v if v is not None else invalids[s][key]
                          for s, v in zip(sheets, values)},
                       "담당자 판별": "", "검토비고": ""})
    for e in extras:
        review.append(e)

    pairs = []
    matrix = pd.DataFrame(index=sheets, columns=sheets, dtype=float)
    for s in sheets:
        matrix.loc[s, s] = 1.0 if trials[s] else None
    for a, b in combinations(sheets, 2):
        common = trials[a].keys() & trials[b].keys()
        matches = sum(trials[a][k]["판별"] == trials[b][k]["판별"] for k in common)
        agreement = matches / len(common) if common else None
        matrix.loc[a, b] = matrix.loc[b, a] = agreement
        pairs.append({"실행A": a, "실행B": b, "공통유효대상": len(common),
                      "일치수": matches, "일치율(공통유효)": agreement,
                      "일치율(전체원본)": matches / m})

    kappa = None
    if complete_counts:
        c = len(complete_counts)
        observed = sum(sum(x[v] * (x[v] - 1) for v in LABELS)
                       / (n * (n - 1)) for x in complete_counts) / c
        expected = sum((sum(x[v] for x in complete_counts) / (c * n)) ** 2
                       for v in LABELS)
        if expected < 1:
            kappa = (observed - expected) / (1 - expected)
    pv = [p["일치율(공통유효)"] for p in pairs if p["일치율(공통유효)"] is not None]
    summary = [
        ("원본 후보 수", m), ("실행 횟수", n),
        ("전체 실행 유효 대상 수", len(complete_counts)),
        ("완전 일치 수", sum(r["완전일치"] for r in details)),
        ("완전 일치율", sum(r["완전일치"] for r in details) / m),
        ("평균 최빈값 일치율(전체실행)", sum(r["일치율(전체실행)"] for r in details) / m),
        ("평균 실행쌍 일치율(공통유효)", sum(pv) / len(pv) if pv else None),
        ("평균 실행쌍 일치율(전체원본)", sum(p["일치율(전체원본)"] for p in pairs) / len(pairs)),
        ("판별 불일치 대상 수", sum(r["판별불일치"] for r in details)),
        ("Y/N 충돌 대상 수", sum(r["Y/N 충돌"] for r in details)),
        ("유효 판별 누락률(오류 포함)", sum(r["미확인수"] for r in details) / (m * n)),
        ("모든 실행 유효 판별 누락 대상 수", sum(r["유효실행수"] == 0 for r in details)),
        ("검토 필요 원본 대상 수", sum(bool(r["검토사유"]) for r in details)),
        ("원본외/키공란 반환 행수", len(extras)),
        ("Fleiss Kappa", kappa), ("Kappa 평가 대상 수", len(complete_counts)),
    ]
    detail_df = pd.DataFrame(details)
    review_cols = list(detail_df.columns) + [f"판별근거:{s}" for s in sheets] + [
        "문제실행", "Trial 엑셀행", "반환값", "반환근거"]
    return (pd.DataFrame(summary, columns=["지표", "값"]), detail_df,
            pd.DataFrame(review, columns=review_cols), pd.DataFrame(manual),
            matrix.rename_axis("실행").reset_index(), pd.DataFrame(pairs))


def write_report(path, summary, stats, details, review, manual, matrix, pairs):
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        summary_name = "01_평가요약"
        sections = [
            ("전체 평가 지표", summary),
            ("실행별 Y/N/보류 통계 (원본 후보 수 기준)", stats),
            ("실행 간 일치도 (공통 유효 대상 기준)", matrix),
            ("실행쌍별 비교 대상 및 일치도", pairs),
            ("검토 및 개선사항", pd.DataFrame({
                "항목": ["평가 해석", "권고판별 규칙", "개선사항(담당자 작성)"],
                "내용": ["일관성은 정확도가 아님. 수동검토 필요.",
                         "유효 판별의 최빈값을 권고. 동률 또는 유효 판별 없음은 보류. 충돌·누락은 별도 검토.",
                         ""]})),
        ]
        row = 0
        for title, frame in sections:
            frame.to_excel(writer, sheet_name=summary_name, index=False, startrow=row + 1)
            ws = writer.sheets[summary_name]
            ws.cell(row + 1, 1, title).font = Font(bold=True, color="17365D", size=12)
            for c in ws[row + 2][:len(frame.columns)]:
                c.fill = PatternFill("solid", fgColor="24476A")
                c.font = Font(bold=True, color="FFFFFF")
            for i, h in enumerate(frame.columns, 1):
                for j in range(row + 3, row + 3 + len(frame)):
                    cell = ws.cell(j, i)
                    if ("일치율" in str(h) or "비율" in str(h) or "판별률" in str(h)
                        or title.startswith("실행 간") and i > 1
                        or frame is summary and i == 2
                        and ("일치율" in str(ws.cell(j, 1).value) or "누락률" in str(ws.cell(j, 1).value))):
                        cell.number_format = "0.0%"
            row += len(frame) + 4
        frames = {"02_전체판별결과": details, "03_검토필요대상": review, "04_수동검토": manual}
        for name, frame in frames.items():
            frame.to_excel(writer, sheet_name=name, index=False)
            ws = writer.sheets[name]
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for c in ws[1]:
                c.fill = PatternFill("solid", fgColor="24476A")
                c.font = Font(bold=True, color="FFFFFF")
            for i, h in enumerate(frame.columns, 1):
                letter = get_column_letter(i)
                if "일치율" in h:
                    for c in ws[letter][1:]:
                        c.number_format = "0.0%"
                    if ws.max_row >= 2:
                        ws.conditional_formatting.add(
                            f"{letter}2:{letter}{ws.max_row}",
                            ColorScaleRule(start_type="num", start_value=0, start_color="F4CCCC",
                                           mid_type="num", mid_value=0.6, mid_color="FFF2CC",
                                           end_type="num", end_value=1, end_color="D9EAD3"))
                if name == "04_수동검토" and h == "담당자 판별" and ws.max_row >= 2:
                    dv = DataValidation(type="list", formula1='"Y,N,보류"', allow_blank=True)
                    dv.showErrorMessage = True
                    dv.error = "Y, N, 보류 중 하나를 선택하세요."
                    ws.add_data_validation(dv)
                    dv.add(f"{letter}2:{letter}{ws.max_row}")
        for ws in writer.sheets.values():
            for col in ws.columns:
                width = min(55, max(12, max(len(str(c.value or "")) for c in col) + 3))
                ws.column_dimensions[col[0].column_letter].width = width
                for c in col:
                    # Excel에서 LLM 출력이나 원본 문자열을 수식으로 실행하지 않도록 보존.
                    if c.data_type == "f":
                        c.data_type = "s"
                    c.alignment = Alignment(vertical="top", wrap_text=True)
        writer.sheets[summary_name].freeze_panes = "B3"


def main():
    parser = argparse.ArgumentParser(description="LLM 반복 판별 일관성 평가")
    parser.add_argument("source", type=Path, help="원본 후보 xlsx")
    parser.add_argument("trials", type=Path, help="실행별 결과 xlsx")
    parser.add_argument("--source-sheet", type=int, default=2, help="원본 시트 번호(1부터 시작)")
    parser.add_argument("--source-header-row", type=int, help="원본 헤더 행 번호")
    parser.add_argument("--trial-header-row", type=int, help="Trial 헤더 행 번호(모든 Trial 공통)")
    parser.add_argument("--sheets", nargs="+", help="평가할 Trial 시트명. 기본 전체 시트")
    parser.add_argument("--output", type=Path, default=Path("LLM_Consistency_Report.xlsx"))
    args = parser.parse_args()
    for v in (args.source_sheet, args.source_header_row, args.trial_header_row):
        if v is not None and v < 1:
            parser.error("시트/헤더 행 번호는 1 이상이어야 합니다.")
    if args.output.resolve() in {args.source.resolve(), args.trials.resolve()}:
        parser.error("출력 경로는 입력과 달라야 합니다.")
    if args.output.exists():
        parser.error("출력 파일이 이미 있습니다. 다른 출력 파일명을 지정하세요.")
    with pd.ExcelFile(args.source, engine="openpyxl") as book:
        if args.source_sheet > len(book.sheet_names):
            parser.error("원본 시트 번호가 범위를 벗어났습니다.")
        source, cols, used_header = read_source(book, book.sheet_names[args.source_sheet - 1],
                                                args.source_header_row)
    print(f"원본 후보 {len(source)}개, 헤더 {used_header}행")
    with pd.ExcelFile(args.trials, engine="openpyxl") as book:
        sheets = args.sheets or book.sheet_names
        if len(sheets) < 2 or len(set(sheets)) != len(sheets):
            parser.error("서로 다른 Trial 시트가 2개 이상 필요합니다.")
        if not set(sheets).issubset(book.sheet_names):
            parser.error("지정한 Trial 시트가 존재하지 않습니다.")
        # 생성 열이 원본 열과 충돌하면 조용히 덮어쓰지 않고 중단.
        reserved = {"유효실행수", "미확인수", "최빈값", "AI 권고판별", "완전일치",
                    "판별불일치", "Y/N 충돌", "검토사유", "판별근거(대표)", "담당자 판별",
                    "검토비고", "문제실행", "Trial 엑셀행", "반환값", "반환근거",
                    "일치율(전체실행)", "일치율(유효실행)"}
        reserved.update(v + " 횟수" for v in LABELS)
        reserved.update(f"{p}:{s}" for p in ("판별", "판별근거") for s in sheets)
        overlap = set(cols) & reserved
        if overlap:
            parser.error(f"원본에 결과용 컬럼명과 중복된 헤더가 있습니다: {sorted(overlap)}")
        trials, invalids, groups, extras, stats = {}, {}, {}, [], []
        for s in sheets:
            v, i, g, e, stat = read_trial(book, s, args.trial_header_row, source)
            trials[s], invalids[s], groups[s] = v, i, g
            extras.extend(e)
            stats.append(stat)
            print(f"{s}: 유효 {len(v)}/{len(source)}, 오류/누락 {len(i)}, 원본외 {len(e)}")
    summary, details, review, manual, matrix, pairs = evaluate(
        source, cols, sheets, trials, invalids, groups, extras)
    write_report(args.output, summary, pd.DataFrame(stats), details, review, manual, matrix, pairs)
    print(f"완료: {args.output}")


if __name__ == "__main__":
    main()
