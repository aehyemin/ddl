# 2026-12-16: 중복 DB Profiler 체크포인트 복구. DB 접속 없음.
# 사용: python 2026-12-16_checkpoint_recover.py "기존 실행폴더 절대경로"
# 입력: manifest.json, excluded.json, profiles.jsonl. 출력: 별도 복구 폴더.
# 모든 worker 종료 후 실행. 원본 수정 금지. 누락/키 충돌/손상 발견 시 중단.
# 동일 순번 SUCCESS 우선, 복수 SUCCESS는 파일상 최초 정상 결과 선택.
# 서로 다른 표본은 합산하지 않고 차이 순번만 recovery_report.json에 기록.
import argparse
import hashlib
import json
import os
from collections import defaultdict
from pathlib import Path
from uuid import uuid4

def read_json(path):
    return json.loads(path.read_text(encoding="utf-8"))

def canonical(x):
    return json.dumps(x, ensure_ascii=False, sort_keys=True, separators=(",", ":"), allow_nan=False)

def snapshot(path):
    st = path.stat()
    return st.st_size, st.st_mtime_ns

def validate(obj, headers, count):
    i = obj["ordinal"]
    p, values = obj["profile"], obj["values"]
    if type(i) is not int or not 1 <= i <= count:
        raise ValueError("Invalid ordinal")
    if not isinstance(p, dict) or not isinstance(values, list):
        raise ValueError("Invalid payload")
    if any(k not in p for k in headers):
        raise ValueError("Missing source field")
    status = p["DB 조회 상태"]
    if status not in ("SUCCESS", "FAILED"):
        raise ValueError("Invalid status")
    if status == "FAILED":
        if values:
            raise ValueError("FAILED with values")
        return
    seen = set()
    rows = nulls = distinct = 0
    for v in values:
        if str(v["No"]) != str(p["No"]):
            raise ValueError("Value No mismatch")
        flag, value, freq = v["SQL NULL"], v["데이터값"], v["빈도"]
        if flag not in ("Y", "N") or not isinstance(value, str) or type(freq) is not int or freq <= 0:
            raise ValueError("Invalid value record")
        if flag == "Y" and value != "":
            raise ValueError("Invalid NULL record")
        key = (flag, value)
        if key in seen:
            raise ValueError("Duplicate value")
        seen.add(key)
        rows += freq
        if flag == "Y":
            nulls += freq
        else:
            distinct += 1
    if (rows, nulls, distinct) != (p["DB 표본 행수"], p["DB NULL 개수"], p["DB 고유값 개수"]):
        raise ValueError("Profile count mismatch")

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("folder", type=Path)
    args = ap.parse_args()
    src = args.folder.resolve()
    if (src / "active.lock").exists():
        raise SystemExit("STOP: active.lock exists. Verify all workers stopped before removing it.")
    paths = [src / n for n in ("manifest.json", "excluded.json", "profiles.jsonl")]
    initial = [snapshot(p) for p in paths]
    manifest, excluded = map(read_json, paths[:2])
    n = manifest["candidate_count"]
    headers = manifest["source_headers"]
    if manifest["version"] != 1 or type(n) is not int or n <= 0:
        raise SystemExit("Invalid manifest")
    if len(excluded) != manifest["excluded_count"]:
        raise SystemExit("Excluded count mismatch")
    groups = defaultdict(list)
    with paths[2].open("rb") as f:
        for line, raw in enumerate(f, 1):
            try:
                if not raw.endswith(b"\n"):
                    raise ValueError("Incomplete line")
                obj = json.loads(raw)
                validate(obj, headers, n)
                groups[obj["ordinal"]].append((line, obj))
            except (ValueError, TypeError, KeyError, UnicodeError):
                raise SystemExit(f"STOP: invalid record at line {line}; original unchanged") from None
    missing = sorted(set(range(1, n+1)) - groups.keys())
    if missing:
        raise SystemExit(f"STOP: missing ordinals {missing[:30]}; count={len(missing)}")
    selected, conflicts, duplicates, failed = [], [], [], []
    for i in range(1, n+1):
        records = groups[i]
        source_versions = {canonical({k: obj["profile"][k] for k in headers}) for _, obj in records}
        if len(source_versions) != 1:
            raise SystemExit(f"STOP: source field conflict at ordinal {i}")
        good = [(line,obj) for line,obj in records if obj["profile"]["DB 조회 상태"] == "SUCCESS"]
        line, obj = (good or records)[0]
        selected.append(obj)
        if len(records) > 1:
            duplicates.append(i)
        if not good:
            failed.append(i)
        variants = {canonical({"profile": {k:v for k,v in item["profile"].items() if k != "DB 조회 시간(ms)"}, "values": item["values"]}) for _,item in good}
        if len(variants) > 1:
            conflicts.append({"ordinal":i,"selected_line":line,"success_lines":[ln for ln,_ in good]})
    source = [{k: obj["profile"][k] for k in headers} for obj in selected]
    keys = [(str(row["시스템"]).strip(),str(row["테이블"]).strip(),str(row["컬럼"]).strip()) for row in source]
    nos = [str(row["No"]).strip() for row in source]
    if len(set(keys)) != n or len(set(nos)) != n or any(not all(k) for k in keys) or any(not x for x in nos):
        raise SystemExit("STOP: duplicate or blank source identifiers")
    # Match original DB Profiler encoding and manifest fingerprint.
    fingerprint = hashlib.sha256(json.dumps({"source":source,"excluded":excluded,"sample_size":manifest["sample_size"]},ensure_ascii=False,default=str,allow_nan=False,separators=(",",":")).encode("utf-8")).hexdigest()
    if fingerprint != manifest["fingerprint"]:
        raise SystemExit("STOP: source fingerprint mismatch; original unchanged")
    if [snapshot(p) for p in paths] != initial or (src/"active.lock").exists():
        raise SystemExit("STOP: source changed during recovery")
    dst = src.with_name(src.name + "_recovered_" + uuid4().hex[:8])
    tmp = dst.with_name(dst.name + ".tmp")
    tmp.mkdir()
    report = {"candidate_count":n,"input_records":sum(map(len,groups.values())),"duplicate_ordinals":len(duplicates),"extra_records":sum(map(len,groups.values()))-n,"success":n-len(failed),"failed":len(failed),"failed_ordinals":failed,"different_success_count":len(conflicts),"different_success_records":conflicts,"policy":"first SUCCESS in file order, otherwise first FAILED; no merging"}
    for name,obj in (("manifest.json",manifest),("excluded.json",excluded),("recovery_report.json",report)):
        (tmp/name).write_text(canonical(obj),encoding="utf-8")
    with (tmp/"profiles.jsonl").open("wb") as f:
        for obj in selected:
            f.write((canonical(obj)+"\n").encode("utf-8"))
        f.flush()
        os.fsync(f.fileno())
    if [snapshot(p) for p in paths] != initial or (src/"active.lock").exists():
        raise SystemExit("STOP: source changed; temporary output not published")
    tmp.rename(dst)
    print("RECOVERED_FOLDER:", dst)
    for k in ("candidate_count","input_records","extra_records","success","failed","different_success_count"):
        print(k.upper()+":", report[k])
    print("Original files unchanged. Review recovery_report.json before conversion.")

if __name__ == "__main__":
    main()
