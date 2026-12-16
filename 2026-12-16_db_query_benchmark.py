# 2026-12-16
# 목적: MSSQL TOP N 표본 DISTINCT / GROUP BY + COUNT 조회 성능 비교.
# 입력: 기존 Read Excel Table.Table (시스템, 테이블, 컬럼), 기존 DB 연결 문자열.
# 사용: 컴포넌트 추가 후 Benchmark Summary 출력 실행. LLM 및 Write File 연결 불필요.
# 출력: Langflow 로그 및 화면 요약만. 엑셀/로그 파일 저장 없음.
# 보안: 승인된 조회 대상과 읽기 전용 계정만 사용. 값, 객체명, 연결 문자열은 로그에 남기지 않음.
# 주의: 시스템명은 실제 스키마로 가정하지 않음. 스키마 미지정 시 유일한 테이블/컬럼만 허용.
# 여러 DB에 걸친 입력은 연결 대상별로 분리해야 함. TOP 표본은 무작위/동일 표본 보장 없음.
# 운영 DB 부하를 고려해 기본 100개, 반복 3회, 순차 실행. 캐시 초기화 없음.
import re
import time
import math
import statistics
from collections import Counter
import pandas as pd
from lfx.custom import Component
from lfx.io import DataFrameInput, SecretStrInput, IntInput, Output
from lfx.schema import DataFrame

def ident(value):
    value = str(value).strip()
    if not re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*", value):
        raise ValueError("Unsupported identifier")
    return "[" + value + "]"

def p95(values):
    ordered = sorted(values)
    return ordered[math.ceil(len(ordered)*0.95)-1] if ordered else None

class DBQueryBenchmark(Component):
    display_name = "DB Query Benchmark"
    description = "DISTINCT vs GROUP BY + COUNT: query and fetch timing, no files"
    name = "DBQueryBenchmark"
    inputs = [
        DataFrameInput(name="source_table", display_name="Source Table", required=True),
        SecretStrInput(name="connection_string", display_name="DB Connection String", required=True),
        IntInput(name="sample_size", display_name="Sample Size", value=500),
        IntInput(name="max_candidates", display_name="Max Candidates", value=100),
        IntInput(name="repeat_count", display_name="Repeat Count", value=3),
        IntInput(name="timeout_seconds", display_name="Query Timeout Seconds", value=30),
    ]
    outputs = [
        Output(name="summary", display_name="Benchmark Summary", method="benchmark"),
    ]

    def benchmark(self) -> DataFrame:
        import pyodbc
        started = time.perf_counter()
        n = int(self.sample_size)
        repeats = int(self.repeat_count)
        limit = int(self.max_candidates)
        timeout = int(self.timeout_seconds)
        if not (1 <= n <= 10000 and 1 <= repeats <= 10 and limit >= 0 and 1 <= timeout <= 120):
            raise ValueError("Invalid benchmark settings")
        df = pd.DataFrame(self.source_table)
        def find(name):
            hits = [c for c in df.columns if "".join(str(c).split()).casefold() == name.casefold()]
            if len(hits) != 1:
                raise ValueError("Required header: " + name)
            return hits[0]
        system, table, column = map(find, ["시스템", "테이블", "컬럼"])
        df = df.drop_duplicates(subset=[system, table, column])
        if limit:
            df = df.head(limit)
        if df.empty:
            raise ValueError("No candidates")
        def log(msg):
            self.log(msg)
        def safe_error(exc):
            state = str(exc.args[0]) if isinstance(exc, pyodbc.Error) and exc.args else ""
            return type(exc).__name__ + (" SQLSTATE=" + state if re.fullmatch(r"[0-9A-Z]{5}", state) else "")
        log(f"START candidates={len(df)} sample={n} repeats={repeats}")
        secret = self.connection_string
        if hasattr(secret, "get_secret_value"):
            secret = secret.get_secret_value()
        conn = None
        cursor = None
        timings = {"DISTINCT": [], "GROUP BY": []}
        failures = Counter()
        attempts = Counter()
        paired = {"DISTINCT": [], "GROUP BY": []}
        metadata_ms = 0.0
        skipped = 0
        mismatch = 0
        conn_ms = 0.0
        try:
            t = time.perf_counter()
            try:
                if secret.strip().lower().startswith("mssql+pyodbc://"):
                    from sqlalchemy import create_engine
                    engine = create_engine(secret)
                    try:
                        args, kwargs = engine.dialect.create_connect_args(engine.url)
                        kwargs.update(timeout=timeout, autocommit=True)
                        conn = pyodbc.connect(*args, **kwargs)
                    finally:
                        engine.dispose()
                else:
                    conn = pyodbc.connect(secret, timeout=timeout, autocommit=True)
                conn.timeout = timeout
                cursor = conn.cursor()
            except Exception as exc:
                raise RuntimeError("Connection failed: " + safe_error(exc)) from None
            conn_ms = (time.perf_counter()-t)*1000
            log(f"CONNECTION {conn_ms:.2f} ms")
            for ordinal, row in enumerate(df.to_dict("records"), 1):
                t = time.perf_counter()
                try:
                    if any(pd.isna(row[k]) or not str(row[k]).strip() for k in (system, table, column)):
                        raise ValueError("Missing identifier")
                    parts = str(row[table]).strip().split(".")
                    if len(parts) not in (1, 2):
                        raise ValueError("Invalid table name")
                    tbl, col = parts[-1].strip(), str(row[column]).strip()
                    ident(tbl)
                    ident(col)
                    sql = (
                        "SELECT TOP (2) c.TABLE_SCHEMA,c.TABLE_NAME,c.COLUMN_NAME "
                        "FROM INFORMATION_SCHEMA.COLUMNS c JOIN INFORMATION_SCHEMA.TABLES t "
                        "ON c.TABLE_CATALOG=t.TABLE_CATALOG AND c.TABLE_SCHEMA=t.TABLE_SCHEMA "
                        "AND c.TABLE_NAME=t.TABLE_NAME WHERE t.TABLE_TYPE='BASE TABLE' "
                        "AND c.TABLE_NAME=? AND c.COLUMN_NAME=?"
                    )
                    params = [tbl, col]
                    if len(parts) == 2:
                        schema = parts[0].strip()
                        ident(schema)
                        sql += " AND c.TABLE_SCHEMA=?"
                        params.append(schema)
                    matches = cursor.execute(sql, *params).fetchall()
                    if len(matches) != 1:
                        raise ValueError("Missing or ambiguous metadata")
                    schema, tbl, col = map(ident, matches[0][:3])
                    sample = f"(SELECT TOP ({n}) {col} AS v FROM {schema}.{tbl}) AS s"
                    queries = {
                        "DISTINCT": f"SELECT DISTINCT v FROM {sample}",
                        "GROUP BY": f"SELECT v, COUNT_BIG(*) AS frequency FROM {sample} GROUP BY v",
                    }
                except Exception as exc:
                    skipped += 1
                    log(f"candidate {ordinal}: SKIP metadata {safe_error(exc)}")
                    continue
                finally:
                    metadata_ms += (time.perf_counter()-t)*1000
                for rep in range(1, repeats+1):
                    order = list(queries)
                    if (ordinal + rep) % 2:
                        order.reverse()
                    result = {}
                    for method in order:
                        attempts[method] += 1
                        t = time.perf_counter()
                        try:
                            rows = cursor.execute(queries[method]).fetchall()
                            elapsed = (time.perf_counter()-t)*1000
                            timings[method].append(elapsed)
                            result[method] = (elapsed, len(rows))
                            log(f"candidate {ordinal}/{len(df)} repeat {rep} {method}: {elapsed:.3f} ms groups={len(rows)}")
                        except Exception as exc:
                            failures[method] += 1
                            log(f"candidate {ordinal} repeat {rep} {method}: FAILED {safe_error(exc)}")
                    if len(result) == 2:
                        for method in result:
                            paired[method].append(result[method][0])
                        if result["DISTINCT"][1] != result["GROUP BY"][1]:
                            mismatch += 1
            summary = []
            for method, values in timings.items():
                pair = paired[method]
                summary.append({
                    "method": method, "attempts": attempts[method], "success": len(values),
                    "failed": failures[method], "total_query_ms": round(sum(values), 3),
                    "mean_ms": round(statistics.mean(values), 3) if values else None,
                    "median_ms": round(statistics.median(values), 3) if values else None,
                    "p95_ms": round(p95(values), 3) if values else None,
                    "paired_count": len(pair), "paired_mean_ms": round(statistics.mean(pair), 3) if pair else None,
                    "paired_total_ms": round(sum(pair), 3), "metadata_skipped": skipped,
                    "group_count_mismatch_pairs": mismatch,
                })
            delta = sum(paired["GROUP BY"])-sum(paired["DISTINCT"])
            count = len(paired["DISTINCT"])
            for item in summary:
                log(str(item))
            log(f"PAIRED GROUP BY - DISTINCT: total={delta:.3f} ms mean={delta/count:.3f} ms" if count else "NO SUCCESSFUL PAIRS")
            log(f"METADATA {metadata_ms:.2f} ms; CONNECTION {conn_ms:.2f} ms; TOTAL {time.perf_counter()-started:.3f} s")
            self.status = f"Completed: {count} successful pairs, {skipped} metadata skips"
            return DataFrame(summary)
        finally:
            if cursor is not None:
                try:
                    cursor.close()
                except Exception:
                    pass
            if conn is not None:
                try:
                    conn.close()
                except Exception:
                    pass
