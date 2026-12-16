# 2026-12-16: DB Profiler 체크포인트 순번 오류 진단 (읽기 전용).
# 사용: python 2026-12-16_checkpoint_check.py "실행폴더 절대경로"
# 입력: manifest.json, profiles.jsonl. 출력: 콘솔 순번/오류 통계.
# 원본 수정/삭제 없음. DB 연결 없음. 데이터값/식별키 출력 없음.
# 기존 worker가 완전히 종료된 뒤 실행 권장.
import argparse
import json
from collections import Counter
from pathlib import Path

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("folder", type=Path)
    args = ap.parse_args()
    folder = args.folder
    manifest = json.loads((folder / "manifest.json").read_text(encoding="utf-8"))
    expected = int(manifest["candidate_count"])
    path = folder / "profiles.jsonl"
    before = path.stat()
    counts = Counter()
    statuses = Counter()
    errors = Counter()
    total = prefix = 0
    previous = None
    def report(kind, detail):
        errors[kind] += 1
        if errors[kind] <= 20:
            print(kind, detail)
    print("EXPECTED:", expected)
    print("ACTIVE LOCK:", (folder / "active.lock").exists())
    with path.open("rb") as f:
        for line_no, raw in enumerate(f, 1):
            total = line_no
            if not raw.endswith(b"\n"):
                report("INCOMPLETE_LINE", f"line={line_no}")
                continue
            try:
                obj = json.loads(raw)
                ordinal = obj["ordinal"]
                status = obj["profile"]["DB 조회 상태"]
                if type(ordinal) is not int or not 1 <= ordinal <= expected:
                    raise ValueError("invalid ordinal")
                if status not in ("SUCCESS", "FAILED") or not isinstance(obj["values"], list):
                    raise ValueError("invalid payload")
            except (ValueError, TypeError, KeyError, UnicodeError):
                report("INVALID_RECORD", f"line={line_no}")
                continue
            counts[ordinal] += 1
            statuses[status] += 1
            if ordinal != line_no:
                report("ORDINAL_MISMATCH", f"line={line_no} ordinal={ordinal}")
            if counts[ordinal] > 1:
                report("DUPLICATE", f"line={line_no} ordinal={ordinal}")
            if previous is not None and ordinal != previous + 1:
                report("SEQUENCE_BREAK", f"line={line_no} previous={previous} ordinal={ordinal}")
            previous = ordinal
            if prefix == line_no - 1 and ordinal == line_no:
                prefix += 1
    after = path.stat()
    highest = max(counts, default=0)
    missing = [i for i in range(1, highest + 1) if i not in counts]
    print("\n=== SUMMARY ===")
    print("TOTAL_LINES:", total)
    print("VALID_RECORDS:", sum(counts.values()))
    print("UNIQUE_ORDINALS:", len(counts))
    print("CONTIGUOUS_PREFIX:", prefix)
    print("HIGHEST_ORDINAL:", highest)
    print("MISSING_WITHIN_PROCESSED:", len(missing), missing[:30])
    print("NOT_YET_PROCESSED_AFTER_HIGHEST:", expected - highest)
    print("DUPLICATE_ORDINALS:", sum(n > 1 for n in counts.values()))
    print("STATUS_COUNTS:", dict(statuses))
    print("ERROR_COUNTS:", dict(errors))
    if (before.st_size, before.st_mtime_ns) != (after.st_size, after.st_mtime_ns):
        print("WARNING: FILE CHANGED DURING CHECK; STOP WORKER AND RECHECK")
    print("READ ONLY: no files modified")
    print("NOTE: source keys and DB identity not verified by this diagnostic.")

if __name__ == "__main__":
    main()
