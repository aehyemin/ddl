# Iter0 판별 보고서 및 정의 후보. 실행 방법은 iter_commonCode.md 참조.
# 03 첫 시트의 LLM 대상과 04 Trial_1~3만 비교한다.
#       원본 식별키가 중복되거나 비어 있으면 오류로 중단한다.
#       원본에 없는 Trial 행은 검토 대상에 기록하되 평가 분모에 포함하지 않는다.
#       최빈판별: 유효 판별 중 최빈값(동률은 Y/N 등으로 표시, 유효값 없으면 공란).
#       안정성기반판별: 동률, Y/N 충돌, 누락/오류가 있으면 보류.
#       2026-12-14 개선: 전체 시행 보류도 검토 대상으로 포함. 일치율 산식 유지.
#       검토필요대상: 전 시행 Y 또는 전 시행 N인 후보만 제외. 원본 외 반환도 포함.
#       수동검토는 검토 필요 원본 후보만 포함하며 AI 결과 없이 독립 검토한다.
#       원본 외 반환은 검토필요대상에만 표시(원본 메타데이터 없음).
#       전체판별결과의 문제 행은 연노랑, Y/N 충돌 셀 및 오류 셀은 연빨강.
#       내부 계산용 완전일치/판별불일치/Y-N 충돌/횟수 등의 컬럼은 출력하지 않는다.
#       일관성은 정확도가 아니다.
# =============================================================================

import argparse
import hashlib
import subprocess
import sys
import json
from openpyxl import Workbook, load_workbook
import re
from collections import Counter, defaultdict
from itertools import combinations
from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

KEY = ["시스템", "테이블", "컬럼"]
LABELS = ("Y", "N", "보류")
ALIASES = {
    "시스템": ("시스템명", "시스템"),
    "테이블": ("테이블명", "테이블"),
    "컬럼": ("컬럼명", "컬럼"),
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


def iter1_exception(row):
    if row.get("DB 조회 상태") != "FAILED":
        return ""
    def compact(v):
        return "".join(str(v).upper().split())
    system = compact(row.get("시스템"))
    table = str(row.get("테이블", "")).strip().rsplit(".", 1)[-1].upper()
    column = str(row.get("컬럼", "")).strip().upper()
    err = compact(row.get("DB 조회 오류"))
    if system == "SRM" and table == "ESIFCST" and err == "COLUMN_NOT_FOUND_OR_NOT_VISIBLE":
        return "SRM 원천 컬럼 미존재"
    if err not in ("OPERATIONALERRORSQLSTATE=HYT00", "OPERATIONALERRORSQLSTATEHYT00", "HYT00"):
        return ""
    if system in ("LAS", "LAS(법무)", "LAS(법무시스템)"):
        if table == "FILES" and column == "DOCUMENTSTRING":
            return "LAS Files.DocumentString 파일 데이터"
        if table == "SIGNEDCONTRACT" or column == "SIGNEDCONTRACT":
            return "LAS SignedContract 문서 데이터"
    if system in ("SFDC", "CRM") and table == "CONTENTVERSION" and column == "VERSIONDATA":
        return "SFDC ContentVersion.VersionData 파일 데이터"
    return ""


def exception_excluded(row):
    reason = iter1_exception(row)
    return bool(reason and row.get("판별 대상 여부") == "N" and row.get("자동 제외 사유") == reason)


def long_excluded(row):
    return (row.get("판별 대상 여부")=="N" and row.get("자동 제외 사유")=="VALUE_TOO_LONG"
            and row.get("DB 조회 상태")=="FAILED" and row.get("DB 조회 오류")=="VALUE_TOO_LONG")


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
        elif source[key].get("판별 대상 여부")=="N" and (items[0]["판별"]!="N" or items[0]["근거"]!=("자동 제외: "+iter1_exception(source[key])+" (LLM 미호출)" if exception_excluded(source[key]) else "자동 제외: VALUE_TOO_LONG (LLM 미호출)" if long_excluded(source[key]) else "자동 제외: 샘플 기준 SQL NULL 또는 문자열 NULL 100% (LLM 미호출)")):
            invalid[key] = "비정상값"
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

        # 최빈판별과 보수적인 안정성기반판별을 분리한다.
        mode_label = "/".join(modes)
        stable_label = modes[0] if complete and len(modes) == 1 and not yn_conflict else "보류"
        all_hold = complete and counts["보류"] == n
        db_failed = metadata.get("DB 조회 상태") != "SUCCESS" and not long_excluded(metadata) and not exception_excluded(metadata)
        needs_review = not full_agreement or all_hold or db_failed
        issues = []
        if db_failed:
            issues.append("DB 조회 실패 또는 미확인")
        if all_hold:
            issues.append("전체 시행 보류")
        if conflict:
            issues.append("Y/N 충돌" if yn_conflict else "판별 불일치")
        if len(modes) > 1:
            issues.append("최빈값 동률")
        for s in sheets:
            if key in invalids[s]:
                issues.append(f"{s}: {invalids[s][key]}")
        row = dict(metadata)
        for s, value in zip(sheets, values):
            row[f"판별:{s}"] = value if value is not None else invalids[s][key]
        row.update({v + " 횟수": counts[v] for v in LABELS})
        row.update({"유효실행수": valid_n, "미확인수": n - valid_n,
                    "최빈판별": mode_label, "안정성기반판별": stable_label,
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
        details.append({**row, **reasons})
        if needs_review:
            review.append({**row, **reasons, "문제실행": "",
                           "Trial 엑셀행": "", "반환값": "", "반환근거": ""})
        # 독립 수동검토: AI 결과, 일치율, 근거는 제공하지 않는다.
        # 원본의 업무 메타데이터와 실제 데이터값만 유지한다.
        excluded = {"공통코드여부", "공통그룹여부", "공통여부", "코드그룹",
                    "공통코드그룹", "공통그룹", "표준화비고", "비고", "판별근거",
                    "ai판별근거", "ai권고판별", "최빈판별", "최빈값", "안정성기반판별"}
        manual_metadata = {h: v for h, v in metadata.items()
                           if norm_header(h) not in excluded and not norm_header(h).startswith("표준화비고") and h not in ("DB 조회 오류","DB 조회 시간(ms)") }
        if needs_review:
            manual.append({**manual_metadata, "공통코드 여부": "", "검토비고": ""})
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

    # 평가요약은 비전문가도 이해할 수 있는 핵심 지표만 표시.
    full_count = sum(r["완전일치"] for r in details)
    all_hold_count = sum(r["완전일치"] and r["안정성기반판별"] == "보류" for r in details)
    summary = [
        ("원본 후보 수", m),
        ("실행 횟수", n),
        ("모든 실행 판별이 동일한 대상 수", full_count),
        ("완전 일치율", full_count / m),
        ("평균 일치율", sum(r["일치율(전체실행)"] for r in details) / m),
        ("검토 필요 원본 대상 수", sum(bool(r["검토사유"]) for r in details)),
        ("최빈판별 Y 대상 수(최소 2표)", sum(r["최빈판별"] == "Y" and r["유효실행수"] >= 2 for r in details)),
        ("안정성기반 Y 대상 수", sum(r["안정성기반판별"] == "Y" for r in details)),
        ("DB 조회 실패 또는 미확인 대상 수", sum(r.get("DB 조회 상태") != "SUCCESS" for r in details)),
        ("전체 시행 보류 대상 수", all_hold_count),
        ("Y/N 충돌 대상 수", sum(r["Y/N 충돌"] for r in details)),
        ("누락 또는 오류가 있는 대상 수", sum(r["미확인수"] > 0 for r in details)),
        ("원본 외 또는 식별키 공란 반환 행수", len(extras)),
    ]
    detail_df = pd.DataFrame(details)
    review_cols = list(detail_df.columns) + [
        "문제실행", "Trial 엑셀행", "반환값", "반환근거"]
    return (pd.DataFrame(summary, columns=["지표", "값"]), detail_df,
            pd.DataFrame(review, columns=review_cols),
            pd.DataFrame(manual, columns=list(manual_metadata) + ["공통코드 여부", "검토비고"]),
            matrix.rename_axis("실행").reset_index(), pd.DataFrame(pairs))


def write_report(path, summary, stats, details, review, manual, matrix, pairs):
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        summary_name = "01_평가요약"
        sections = [
            ("시트 구성 및 판별 기준", pd.DataFrame({
                "항목": ["01_평가요약", "02_전체판별결과", "03_검토필요대상",
                         "04_수동검토", "최빈판별", "안정성기반판별",
                         "완전 일치율", "평균 일치율", "색상 기준", "해석 주의",
                         "05_값확인필요", "별도 공통코드 정의후보"],
                "내용": [
                    "전체 반복 판별의 일치율 및 실행별 Y/N/보류 건수. 03 파일 1번 시트만 평가합니다.",
                    "원본 후보 전체와 실행별 판별값 및 두 가지 종합 판별 결과.",
                    "DB 조회 성공 및 모든 시행 Y 또는 N 일치만 제외. DB 실패, 전체 시행 보류, 불일치, 누락·중복·공란·비정상값 및 원본 외 반환 포함.",
                    "검토 필요 원본 후보만 제공. AI 결과 없이 독립 판별하며 공통코드 여부와 검토비고를 직접 작성. 원본 외 반환은 3번 시트에서 확인.",
                    "유효 판별 중 가장 많이 나온 값. 동률은 Y/N 등으로 표시하며 유효값이 없으면 공란.",
                    "모든 실행이 유효하고 최빈값이 단일하며 Y/N 충돌이 없으면 최빈값, 그 외에는 보류.",
                    "모든 실행에서 동일한 유효 판별을 받은 후보 수 / LLM 판별 대상 수.",
                    "후보별 최빈값 횟수 / 전체 실행 횟수의 평균. 누락도 분모에 포함.",
                    "2번 시트: 연노랑은 검토 필요 행, 연빨강은 Y/N 충돌 또는 누락·중복·공란·비정상값 셀.",
                    "일치율은 반복 판별의 안정성을 나타내며 정확도를 보장하지 않음.",
                    "정의후보 추출 시 원본 데이터값, DB 조회 상태 및 조회 실패 또는 유효값 없음 확인.",
                    "수동판별 우선, 미입력 시 최빈판별 Y(최소 2표) 중 DB 조회 성공 후보의 유효 고유값을 별도 파일의 컬럼별 요약과 코드별 상세에 저장. 불일치 후보는 검토 대상에도 유지.",
                ]})),
            ("핵심 평가 지표", summary),
            ("실행별 판별 건수", stats[["실행", "Y", "N", "보류", "유효판별수",
                                      "누락", "중복", "공란", "비정상값", "원본외/키공란 행수"]]),
            ("개선사항 (담당자 작성)", pd.DataFrame({"내용": [""]})),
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
        # 내부 계산 변수는 유지하고, 사람이 검토할 핵심 컬럼만 출력한다.
        internal_cols = ["완전일치", "판별불일치", "Y/N 충돌", "유효실행수",
                         "미확인수", "일치율(유효실행)", "Y 횟수", "N 횟수", "보류 횟수"]
        frames = {"02_전체판별결과": details, "03_검토필요대상": review, "04_수동검토": manual}
        for name, frame in frames.items():
            frame = frame.drop(columns=internal_cols, errors="ignore").rename(
                columns={"일치율(전체실행)": "일치율"})
            if name in ("02_전체판별결과", "03_검토필요대상"):
                # 원본에서 가져온 미작성 판별/그룹 컬럼은 비교 시트에서 제외.
                unused = {"공통코드여부", "공통그룹여부", "공통여부", "코드그룹",
                          "공통코드그룹", "공통그룹"}
                frame = frame.drop(columns=[h for h in frame.columns
                                            if norm_header(h) in unused])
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
                if name == "04_수동검토" and h == "공통코드 여부" and ws.max_row >= 2:
                    dv = DataValidation(type="list", formula1='"Y,N,보류"', allow_blank=True)
                    dv.showErrorMessage = True
                    dv.error = "Y, N, 보류 중 하나를 선택하세요."
                    ws.add_data_validation(dv)
                    dv.add(f"{letter}2:{letter}{ws.max_row}")
            if name == "02_전체판별결과":
                # 문제 행 전체를 연노랑으로, 해당 실행 결과 셀을 연빨강으로 강조.
                yellow = PatternFill("solid", fgColor="FFF2CC")
                red = PatternFill("solid", fgColor="F4CCCC")
                trial_cols = [(i, h) for i, h in enumerate(frame.columns, 1)
                              if h.startswith("판별:")]
                for r, item in enumerate(details.to_dict("records"), 2):
                    if item["검토사유"]:
                        for cell in ws[r]:
                            cell.fill = yellow
                    for i, h in trial_cols:
                        value = item[h]
                        if value not in LABELS or (item["Y/N 충돌"] and value in ("Y", "N")):
                            ws.cell(r, i).fill = red
        for ws in writer.sheets.values():
            for col in ws.columns:
                width = min(55, max(12, max(len(str(c.value or "")) for c in col) + 3))
                ws.column_dimensions[col[0].column_letter].width = width
                for c in col:
                    # Excel에서 LLM 출력이나 원본 문자열을 수식으로 실행하지 않도록 보존.
                    if c.data_type == "f":
                        c.data_type = "s"
                    c.alignment = Alignment(vertical="top", wrap_text=True)
        summary_ws = writer.sheets[summary_name]
        summary_ws.column_dimensions["A"].width = 38
        summary_ws.column_dimensions["B"].width = 92
        # 설명 문장이 여러 줄이어도 잘리지 않도록 높이 확보.
        for r in range(3, 15):
            summary_ws.row_dimensions[r].height = 36
        summary_ws.freeze_panes = "A3"


def main():
    parser = argparse.ArgumentParser(description="LLM 반복 판별 일관성 평가")
    parser.add_argument("source", type=Path, help="원본 후보 xlsx")
    parser.add_argument("trials", type=Path, help="실행별 결과 xlsx")
    parser.add_argument("--source-sheet", type=int, default=None, help="원본 시트 번호(기본 LLM 판별 대상 이름으로 선택)")
    parser.add_argument("--source-header-row", type=int, help="원본 헤더 행 번호")
    parser.add_argument("--trial-header-row", type=int, help="Trial 헤더 행 번호(모든 Trial 공통)")
    parser.add_argument("--sheets", nargs="+", help="평가할 Trial 시트명. 기본 3모델 또는 Trial_1~Trial_3")
    parser.add_argument("--output", type=Path, default=Path("05_ITER0_판별보고서_최빈.xlsx"))
    parser.add_argument("--codes-output", type=Path, help="공통코드 정의후보 출력 경로 (기본: 보고서 폴더의 06_ITER0_공통코드_정의후보_최빈.xlsx)")
    parser.add_argument("--value-separator", help="원본 데이터값 구분자 (예: 쉼표). 미지정 시 JSON 배열 또는 단일값만 자동 해석")
    parser.add_argument("--manual-report", type=Path, help="수동검토 완료된 이전 Consistency 파일")
    parser.add_argument("--checkpoint-dir", type=Path, required=True, help="Flow 1 profiles.jsonl 실행폴더")
    parser.add_argument("--trials-ready", action="store_true", help="이전 명령과 호환되는 옵션(현재는 입력 자체가 Trial 시트)")
    args = parser.parse_args()
    for v in (args.source_sheet, args.source_header_row, args.trial_header_row):
        if v is not None and v < 1:
            parser.error("시트/헤더 행 번호는 1 이상이어야 합니다.")
    codes_output = args.codes_output or args.output.with_name("06_ITER0_공통코드_정의후보_최빈.xlsx")
    inputs = {args.source.resolve(), args.trials.resolve()}
    if args.manual_report:
        inputs.add(args.manual_report.resolve())
    outputs = [args.output, codes_output]
    if len({p.resolve() for p in outputs}) != len(outputs) or any(p.resolve() in inputs for p in outputs):
        parser.error("두 출력 경로는 서로 및 모든 입력 경로와 달라야 합니다.")
    for p in outputs:
        if p.suffix.lower() != ".xlsx":
            parser.error(f"출력은 .xlsx 파일이어야 합니다: {p}")
        if p.exists():
            parser.error(f"출력 파일이 이미 있습니다: {p}. --output / --codes-output 으로 새 파일명을 지정하세요.")
    with pd.ExcelFile(args.source, engine="openpyxl") as book:
        if book.sheet_names[:3] != ["LLM 판별 대상","LLM 판별 비대상","미존재 및 조회 실패"] or args.source_sheet not in (None, 1):
            parser.error("최신 03 파일의 1번 시트만 판별 보고서에 사용할 수 있습니다.")
        source, cols, used_header = read_source(book, book.sheet_names[0], args.source_header_row)
        if any(r.get("판별 대상 여부") != "Y" or r.get("DB 조회 상태") != "SUCCESS" for r in source.values()):
            parser.error("1번 시트에 판별 비대상 또는 조회 실패가 있습니다.")
        if "Column 설명" not in cols or any(k[0].upper() not in {"EAM","EQUIS","MDM","LIMS","LIMS1","LIMS2"} for k in source):
            parser.error("Iter0 분리 조회용 03 파일을 확인하세요.")
    print(f"원본 후보 {len(source)}개, 헤더 {used_header}행")
    # 신규 통합 파일의 Trial 시트만 평가. 보류/오류는 참고용이며 중복 집계하지 않는다.
    with pd.ExcelFile(args.trials, engine="openpyxl") as book:
        models = ["Nemotron", "GLM 5.3 NVFP4", "Qwen 3.5 397B"]
        sheets = args.sheets or (models if set(models).issubset(book.sheet_names) else ["Trial_1","Trial_2","Trial_3"])
        if len(sheets) != 3 or len(set(sheets)) != 3:
            parser.error("서로 다른 Trial 시트 3개가 필요합니다.")
        if not set(sheets).issubset(book.sheet_names):
            parser.error("Trial_1~3 시트가 없습니다. ITER1 통합 Result Exporter 결과 또는 기존 분리 완료 Trial 파일을 지정하세요.")
        # 생성 열이 원본 열과 충돌하면 조용히 덮어쓰지 않고 중단.
        reserved = {"유효실행수", "미확인수", "최빈값", "AI 권고판별", "최빈판별", "안정성기반판별", "완전일치",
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
    rows, issues, summaries, comparison = build_code_details(args.checkpoint_dir, details, args.value_separator, args.manual_report)
    # 임시 파일을 모두 완성한 뒤 최종 위치에 직접 재저장한다.
    # Windows/보안 환경에서 임시 폴더 파일 이동 후 Excel 열기 실패가 보고되어 재저장 방식을 사용.
    from tempfile import TemporaryDirectory
    with TemporaryDirectory(dir=args.output.resolve().parent) as report_dir, TemporaryDirectory(dir=codes_output.resolve().parent) as codes_dir:
        report_tmp = Path(report_dir) / "report.xlsx"
        codes_tmp = Path(codes_dir) / "codes.xlsx"
        write_report(report_tmp, summary, pd.DataFrame(stats), details, review, manual, matrix, pairs)
        write_code_outputs(report_tmp, codes_tmp, rows, issues, summaries, codes_output.name, comparison)
        created = []
        try:
            save_verified_workbook(report_tmp, args.output, created)
            save_verified_workbook(codes_tmp, codes_output, created)
        except Exception:
            # 이번 실행에서 새로 만든 파일만 정리. 기존 파일 및 입력은 건드리지 않는다.
            for p in created:
                p.unlink(missing_ok=True)
            raise
    print(f"판별보고서: {args.output}")
    print(f"공통코드 정의후보: {codes_output} / {len(summaries)}개 컬럼 / {len(rows)}행")


def save_verified_workbook(temp_path, final_path, created):
    """사용자가 성공한 openpyxl 재저장 방식으로 최종 위치에 새 XLSX를 생성."""
    from zipfile import ZipFile

    wb = load_workbook(temp_path)
    try:
        expected_sheets = wb.sheetnames
        # x 모드로 파일을 직접 생성: 기존 파일을 덮어쓰거나 이동하지 않는다.
        with final_path.open("xb") as stream:
            created.append(final_path)
            wb.save(stream)
    finally:
        wb.close()

    # 파일 전체 ZIP CRC와 워크북 시트 구성을 다시 검증한다.
    with ZipFile(final_path) as archive:
        bad = archive.testzip()
        if bad is not None:
            raise ValueError(f"엑셀 ZIP 검증 실패: {final_path} / {bad}")
    check = load_workbook(final_path, read_only=True)
    try:
        if check.sheetnames != expected_sheets:
            raise ValueError(f"엑셀 시트 검증 실패: {final_path}")
    finally:
        check.close()


def original_values(raw, count, sep):
    # 구분자를 추측하지 않는다. 기존 문자열의 앞뒤 공백도 값의 일부일 수 있음.
    if raw == "":
        return [], "기존 데이터값 공란" if count not in ("","0") else ""
    try:
        expected=int(float(count))
    except (ValueError, TypeError):
        return [], "기존 고유값 개수 확인 필요"
    try:
        obj=json.loads(raw)
    except (ValueError, TypeError):
        obj=None
    if isinstance(obj,list) and all(x is None or isinstance(x,(str,int,float,bool)) for x in obj):
        if any(x is None for x in obj):
            return [], "원본 배열 NULL 의미 확인 필요"
        vals=[str(x) for x in obj]
    elif expected==1:
        vals=[raw]
    elif sep:
        vals=raw.split(sep)
    else:
        return [], "원본 구분자 미지정"
    if len(set(vals))!=expected or any(v=="" or v.strip().casefold()=="null" for v in vals):
        return [], "원본 고유값 개수/공란/NULL 확인 필요"
    return list(dict.fromkeys(vals)), ""

def summary_codes(values):
    """Quote ambiguous tokens. Never cut a code in half to fit an Excel cell."""
    def quote(v):
        if not v or v.strip() != v or any(c in v for c in ('/', '"', '\n', '\r')):
            return '"' + v.replace('"', '""') + '"'
        return v

    parts = [quote(v) for v in values]
    separator = " / "
    joined = separator.join(parts)
    if len(joined.encode("utf-16-le")) <= 65534:
        return joined
    kept = []
    used = 0
    for part in parts:
        cost = len(part.encode("utf-16-le")) // 2 + (len(separator) if kept else 0)
        if used + cost > 32767 - 64:
            break
        kept.append(part)
        used += cost
    return separator.join(kept) + f" … [외 {len(parts)-len(kept)}개, 상세 시트 참조]"


def candidate_decision(row, manual_label):
    if manual_label:
        return manual_label
    # 세 모델 중 유효 판별이 하나뿐이면 단독 최빈값을 채택하지 않는다.
    if row["유효실행수"] < 2 or "/" in row["최빈판별"]:
        return "보류"
    return row["최빈판별"] or "보류"


def build_code_details(checkpoint_dir, details, separator, manual_path):
    # Read full values only for selected columns, verify source/profile identity for all rows.
    by_no={str(r["No"]).strip():r for r in details.to_dict("records")}
    if len(by_no)!=len(details): raise ValueError("Duplicate No in Profile")
    manual={}
    if manual_path:
        df=pd.read_excel(manual_path,sheet_name="04_수동검토",dtype=str,keep_default_na=False)
        for r in df.to_dict("records"):
            k=tuple(str(r[c]).strip() for c in KEY)
            d=r["공통코드 여부"].strip()
            if k in manual or (d and d not in LABELS): raise ValueError("수동검토 중복/판별값 오류")
            manual[k]=d
        review_keys={tuple(str(r[c]).strip() for c in KEY) for r in by_no.values() if r["검토사유"]}
        if not set(manual).issubset(review_keys): raise ValueError("수동검토 대상 불일치")
    manifest=json.loads((checkpoint_dir/"manifest.json").read_text(encoding="utf-8"))
    if manifest.get("schema_policy")!="iter1_v1": raise ValueError("ITER1 checkpoint required")
    if manifest.get("iter0_mapping")!=2:
        raise ValueError("Iter0 분리 조회 체크포인트가 필요합니다.")
    pairs={}
    rows=[];issues=[];summaries=[];seen=set();count=0
    with (checkpoint_dir/"profiles.jsonl").open("rb") as fp:
        for i,line in enumerate(fp,1):
            if not line.endswith(b"\n"): raise ValueError("Incomplete checkpoint")
            obj=json.loads(line);p=obj["profile"];no=str(p["No"]).strip()
            if obj["ordinal"]!=i or no in seen: raise ValueError("Checkpoint ordinal/No mismatch")
            count+=1;seen.add(no)
            system=str(p["시스템"]).strip().upper()
            if system=="LIMS" and manifest.get("lims_source")=="prefer_v2_keep_v1_only":
                system="LIMS1"  # 비교표에서만 원래 버전으로 표시한다.
            if system in ("LIMS1","LIMS2"):
                table,col=(str(p[h]).strip() for h in ("테이블","컬럼"))
                pair=pairs.setdefault((table.casefold(),col.casefold()),{"테이블":table,"컬럼":col})
                if system in pair:
                    raise ValueError("LIMS 중복 키 No "+no)
                decision="판별 대상 외" if p["DB 조회 상태"]=="SUCCESS" else "조회 실패"
                if no in by_no:
                    row=by_no[no]
                    decision=candidate_decision(row, manual.get(tuple(str(row[h]).strip() for h in KEY)))
                values={v["데이터값"] for v in obj.get("values",[]) if v["SQL NULL"]=="N" and v["데이터값"].strip().casefold()!="null"} if p["DB 조회 상태"]=="SUCCESS" else None
                pair[system]=(no,decision,values)
            if no not in by_no: continue # supports test Max Rows subset
            r=by_no[no]
            digest=hashlib.sha256(json.dumps(obj,ensure_ascii=False,sort_keys=True,separators=(",",":")).encode("utf-8")).hexdigest()
            if r.get("DB 레코드 SHA256")!=digest or any(str(p[k]).strip()!=str(r[k]).strip() for k in KEY):
                raise ValueError("Profile/checkpoint identity mismatch: No "+no)
            key=tuple(str(r[c]).strip() for c in KEY)
            if r.get("판별 대상 여부")=="N": continue
            md=manual.get(key,"")
            if candidate_decision(r, md)!="Y": continue
            trace={"No":no,**dict(zip(KEY,key))}
            groups=obj["values"]
            vals=[v["데이터값"] for v in groups if v["SQL NULL"]=="N" and v["데이터값"].strip().casefold()!="null"]
            if p["DB 조회 상태"]=="SUCCESS" and len(vals)!=int(r["고유값 개수"]):
                raise ValueError("Profile/checkpoint distinct mismatch: No "+no)
            if p["DB 조회 상태"]!="SUCCESS" or not vals:
                issues.append({**trace,"Column 설명":r.get("Column 설명",""),"확인사항":"DB 조회 실패" if p["DB 조회 상태"]!="SUCCESS" else "유효 고유값 없음","데이터값":r.get("데이터값","")})
                continue
            vals = list(dict.fromkeys(vals))
            label = str(r.get("Column 설명","") or "").strip()
            if label != str(p.get("Column 설명","") or "").strip():
                raise ValueError("03 Column 설명과 체크포인트 불일치 No "+no)
            common = {**trace, "최빈판별":r["최빈판별"], "안정성기반판별":r["안정성기반판별"],
                      "코드그룹":"", "코드그룹명":label, "코드명":"",
                      "원천 데이터 타입":p.get("DB 데이터 타입",""),
                      "원천 데이터 길이":p.get("DB 데이터 길이","")}
            summaries.append({**common, "Column 설명":r.get("Column 설명",""),
                              "고유값 개수":len(vals), "코드":summary_codes(vals)})
            rows.extend({**common, "코드":value} for value in vals)
    if count!=int(manifest["candidate_count"]) or not set(by_no).issubset(seen): raise ValueError("Checkpoint incomplete or missing Profile No")
    comparison=[]
    for pair in pairs.values():
        a,x,v=pair.get("LIMS1",("", "대상 없음",None))
        b,y,w=pair.get("LIMS2",("", "대상 없음",None))
        ok=v is not None and w is not None
        comparison.append({"테이블":pair["테이블"],"컬럼":pair["컬럼"],"LIMS1 No":a,"LIMS2 No":b,
            "LIMS1 판별":x,"LIMS2 판별":y,
            "표본 코드값 비교":("일치" if v==w else "차이") if ok and (v or w) else "비교 불가",
            "LIMS1 전용 값 수":len(v-w) if ok else None,"LIMS2 전용 값 수":len(w-v) if ok else None})
    return rows,issues,summaries,comparison


def write_code_outputs(report_path, codes_path, rows, issues, summaries, codes_name, comparison):
    report=load_workbook(report_path)
    codes=Workbook()
    codes.remove(codes.active)

    def add(wb,name,headers,records,fill_pending=False):
        ws=wb.create_sheet(name)
        ws.append(headers)
        for c in ws[1]:
            c.fill=PatternFill("solid",fgColor="24476A")
            c.font=Font(bold=True,color="FFFFFF")
        pending=[headers.index(h)+1 for h in ("코드그룹","코드그룹명","코드명") if h in headers]
        yellow=PatternFill("solid",fgColor="FFF2CC")
        for row_idx, record in enumerate(records, 2):
            values=[record.get(h,"") for h in headers]
            ws.append(values)
            for j,value in enumerate(values,1):
                if isinstance(value,str):
                    ws.cell(row_idx,j).data_type="s"
            if fill_pending:
                for j in pending:
                    if not values[j-1]:
                        ws.cell(row_idx,j).fill=yellow
        ws.freeze_panes="A2"
        ws.auto_filter.ref=ws.dimensions
        for i,h in enumerate(headers,1):
            ws.column_dimensions[get_column_letter(i)].width=38 if h in ("공통코드","Column 설명","확인사항","검토사유","원본 데이터값","원본에만 존재하는 값") else 24

    headers=["No","시스템","테이블","컬럼","코드그룹","코드그룹명","코드","코드명","원천 데이터 타입","원천 데이터 길이","최빈판별","안정성기반판별"]
    summary_headers = headers[:4] + ["Column 설명", "고유값 개수"] + headers[4:]
    if sum(r["고유값 개수"] for r in summaries) != len(rows):
        raise ValueError("요약 고유값 합계와 상세 행 수가 다릅니다.")
    add(codes, "공통코드_정의후보_요약", summary_headers, summaries, fill_pending=True)
    summary = codes.worksheets[0]
    summary.column_dimensions["I"].width = 64
    summary.column_dimensions["F"].width = 16
    summary.column_dimensions["A"].width = 12
    from openpyxl.comments import Comment
    summary["I1"].comment = Comment('코드 구분자는 / 입니다. 값 안에 /가 있으면 큰따옴표로 묶습니다. 긴 목록의 전체 값은 상세 시트를 확인하세요.', 'ITER1')
    for i in range(0,max(1,len(rows)),1048575):
        add(codes,"공통코드_정의후보_상세"+("_"+str(i//1048575+1) if i else ""),
            headers,rows[i:i+1048575],fill_pending=True)
    add(report,"05_값확인필요",["No","시스템","테이블","컬럼","Column 설명","확인사항","데이터값"],issues)
    add(report,"LIMS_비교",["테이블","컬럼","LIMS1 No","LIMS2 No","LIMS1 판별","LIMS2 판별","표본 코드값 비교","LIMS1 전용 값 수","LIMS2 전용 값 수"],comparison)
    ws=report["01_평가요약"]
    ws.append(["공통코드 정의후보 파일",codes_name])
    ws.append(["공통코드 정의후보 컬럼 수",len(summaries)])
    ws.append(["공통코드 정의후보 데이터 행수",len(rows)])
    ws.append(["값 확인 필요 후보 수",len(issues)])
    ws.append(["상세 생성 기준","수동판별 우선, 미입력 시 최빈판별 Y(최소 2표) + DB 조회 성공. 실제 DB 유효 고유값만 추출. 코드그룹 및 코드명은 후속 작성."])
    for c in ws[ws.max_row]:
        c.alignment=Alignment(vertical="top",wrap_text=True)
    ws.row_dimensions[ws.max_row].height=36
    report.save(report_path)
    codes.save(codes_path)
    report.close()
    codes.close()


if __name__ == "__main__":
    main()
