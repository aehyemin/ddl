# 2026-12-16: 전체 후보 MSSQL TOP 500 프로파일링. LLM 호출 없음.
# Read Excel.Table -> DB Profiler.Source Table -> Saved Profile 실행.
# 원본 및 전체 그룹을 profiles.jsonl에 컬럼별 flush, 100개마다 fsync. Excel은 별도 변환.
# 2026-12-16 성능 개선: 파일 핸들 재사용, 로그 핸들 재사용, 종료 시 fsync.
# 프로세스 중단 시 flush된 데이터 재개 가능. OS/전원 장애 시 마지막 동기화 이후 데이터 유실 가능.
# Resume Directory: 이전 실행 폴더 절대경로. 같은 입력/DB/표본 크기만 재개.
# 기존 작업이 종료된 것을 확인하고 재개. 동일 폴더 동시 실행 금지.
# 승인된 단일 DB의 입력만 사용. 시스템명은 스키마로 자동 간주하지 않음.
# 스키마 미지정 시 유일한 물리 테이블/컬럼만 허용. 읽기 전용 계정 필수.
# TOP 표본은 전체 분포를 보장하지 않음. 전체 그룹은 Values에 보존.
import json
import os
import hashlib
import re
import time
from pathlib import Path
from uuid import uuid4
from datetime import datetime
import pandas as pd
from lfx.custom import Component
from lfx.io import DataFrameInput, SecretStrInput, StrInput, IntInput, Output
from lfx.schema import DataFrame

def norm(x):
    return "".join(str(x).split()).casefold()

def ident(x):
    x = str(x).strip()
    if not re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*", x):
        raise ValueError("Unsupported identifier")
    return "[" + x + "]"

def encoded(obj):
    return json.dumps(obj,ensure_ascii=False,default=str,allow_nan=False,separators=(",",":"))

def atomic_json(path,obj):
    temp=path.with_name(path.name+".tmp")
    with temp.open("w",encoding="utf-8") as f:
        f.write(encoded(obj))
        f.flush()
        os.fsync(f.fileno())
    temp.replace(path)

def scan_checkpoint(path, source):
    done=success=0
    with path.open("a+b") as f:
        f.seek(0)
        while True:
            offset=f.tell()
            line=f.readline()
            if not line:
                break
            if not line.endswith(b"\n"):
                f.truncate(offset)
                f.flush()
                os.fsync(f.fileno())
                break
            obj=json.loads(line)
            if done>=len(source) or obj["ordinal"]!=done+1:
                raise ValueError("Checkpoint ordinal mismatch")
            p=obj["profile"]
            if any(str(p[k])!=str(source[done][k]) for k in ("No","시스템","테이블","컬럼")):
                raise ValueError("Checkpoint key mismatch")
            if p["DB 조회 상태"] not in ("SUCCESS","FAILED"):
                raise ValueError("Invalid checkpoint status")
            done+=1
            success+=p["DB 조회 상태"]=="SUCCESS"
    return done,success

class DBProfiler(Component):
    display_name = "DB Profiler"
    description = "Profile all candidates with durable JSONL checkpoints; convert Excel separately"
    name = "DBProfiler"
    inputs = [
        DataFrameInput(name="source_table", display_name="Source Table", required=True),
        SecretStrInput(name="connection_string", display_name="DB Connection String", required=True),
        IntInput(name="sample_size", display_name="Sample Size", value=500),
        IntInput(name="timeout_seconds", display_name="Query Timeout Seconds", value=30),
        StrInput(name="output_directory", display_name="Output Directory", value="./db_profile_results"),
        StrInput(name="resume_directory", display_name="Resume Directory", value="", required=False),
    ]
    outputs = [Output(name="saved_profile", display_name="Saved Profile", method="run")]

    def run(self) -> DataFrame:
        import pyodbc
        df = pd.DataFrame(self.source_table).copy()
        required = ["No","시스템","테이블","컬럼","표준 한글 컬럼명","데이터값","고유값 개수","공통코드 여부","코드그룹","표준화 비고 (V4.5)"]
        for name in required:
            hits = [c for c in df.columns if norm(c)==norm(name)]
            if len(hits)!=1:
                raise ValueError("Required header: "+name)
            df.rename(columns={hits[0]:name}, inplace=True)
        df = df[required].fillna("")
        # 식별키 공란 행은 조회하지 않고 별도 시트에 보존한다.
        blank_mask = df[["시스템","테이블","컬럼"]].apply(
            lambda c:c.astype(str).str.strip().eq("")
        ).any(axis=1)
        excluded = df.loc[blank_mask].copy()
        excluded["제외 사유"] = "시스템/테이블/컬럼 식별키 공란"
        df = df.loc[~blank_mask].copy()
        if df.empty:
            raise ValueError(f"No valid candidates: {len(excluded)} blank source keys")
        if df["No"].astype(str).str.strip().eq("").any() or df["No"].astype(str).str.strip().duplicated().any():
            raise ValueError("Blank/duplicate No among valid source keys")
        if df[["시스템","테이블","컬럼"]].apply(lambda c:c.astype(str).str.strip()).duplicated().any():
            raise ValueError("Duplicate source key")
        n, timeout = int(self.sample_size), int(self.timeout_seconds)
        if not 1<=n<=500 or not 1<=timeout<=120:
            raise ValueError("Invalid sample size or timeout")
        source=df.to_dict("records")
        omitted=excluded.to_dict("records")
        fingerprint=hashlib.sha256(encoded({"source":source,"excluded":omitted,"sample_size":n}).encode("utf-8")).hexdigest()
        resume=str(self.resume_directory or "").strip()
        if resume:
            folder=Path(resume).expanduser().resolve()
            manifest=json.loads((folder/"manifest.json").read_text(encoding="utf-8"))
            if manifest.get("version")!=1 or manifest.get("fingerprint")!=fingerprint or manifest.get("candidate_count")!=len(source):
                raise ValueError("Resume input/sample mismatch; use original input or new run")
            if not (folder/"profiles.jsonl").is_file() or not (folder/"excluded.json").is_file():
                raise ValueError("Resume checkpoint files missing")
        else:
            folder=Path(self.output_directory).expanduser().resolve()/(datetime.now().strftime("%Y%m%d_%H%M%S")+"_"+uuid4().hex[:8])
            folder.mkdir(parents=True)
            manifest={"version":1,"fingerprint":fingerprint,"candidate_count":len(source),"excluded_count":len(omitted),"source_headers":required,"sample_size":n,"db_identity":None}
            atomic_json(folder/"excluded.json",omitted)
            atomic_json(folder/"manifest.json",manifest)
            (folder/"profiles.jsonl").touch(exist_ok=False)
        checkpoint=folder/"profiles.jsonl"
        started = time.monotonic()
        log_fp=None
        checkpoint_fp=None
        def log(s):
            line=f"+{time.monotonic()-started:.3f}s {s}\n"
            if log_fp is not None:
                log_fp.write(line)
                log_fp.flush()
            else:
                with (folder/"progress.log").open("a",encoding="utf-8") as f:
                    f.write(line)
        def err(e):
            state = str(e.args[0]) if isinstance(e,pyodbc.Error) and e.args else ""
            return type(e).__name__ + (" SQLSTATE="+state if re.fullmatch(r"[A-Z0-9]{5}",state) else "")
        secret = self.connection_string
        if hasattr(secret,"get_secret_value"):
            secret=secret.get_secret_value()
        conn=None
        cursor=None
        # Exclusive marker: never resume a folder while another worker is active.
        lock=folder/"active.lock"
        try:
            fd=os.open(str(lock),os.O_CREAT|os.O_EXCL|os.O_WRONLY)
            os.close(fd)
        except FileExistsError:
            raise RuntimeError("Active lock exists. Verify previous worker stopped before removing active.lock.") from None
        try:
            done,success=scan_checkpoint(checkpoint,source)
            log_fp=(folder/"progress.log").open("a",encoding="utf-8")
            log(f"START {len(source)} candidates; resume={done}; excluded={len(omitted)}; fsync_every=100")
            if done==len(source):
                log("END checkpoint already complete; no DB connection")
                self.status=str(folder)
                return DataFrame([{"실행폴더":str(folder),"전체":done,"성공":success,"실패":done-success,"식별키 공란 제외":len(omitted),"로그":str(folder/"progress.log")}])
            try:
                if secret.strip().lower().startswith("mssql+pyodbc://"):
                    from sqlalchemy import create_engine
                    engine=create_engine(secret)
                    try:
                        args, kwargs=engine.dialect.create_connect_args(engine.url)
                        kwargs.update(timeout=timeout,autocommit=True)
                        conn=pyodbc.connect(*args,**kwargs)
                    finally:
                        engine.dispose()
                else:
                    conn=pyodbc.connect(secret,timeout=timeout,autocommit=True)
                conn.timeout=timeout
                cursor=conn.cursor()
                identity=cursor.execute("SELECT CAST(SERVERPROPERTY(\'ServerName\') AS nvarchar(128)), DB_NAME()").fetchone()
                db_identity=hashlib.sha256(encoded(list(identity)).encode("utf-8")).hexdigest()
                if manifest["db_identity"] is not None and manifest["db_identity"]!=db_identity:
                    raise ValueError("Resume DB target mismatch")
                manifest["db_identity"]=db_identity
                atomic_json(folder/"manifest.json",manifest)
            except Exception as e:
                log("CONNECTION FAILED "+err(e))
                raise RuntimeError("DB connection failed: "+err(e)) from None
            log("CONNECTION OK")
            checkpoint_fp=checkpoint.open("ab")
            pending_sync=0
            for i,row in enumerate(source[done:],done+1):
                values=[]
                start=time.monotonic()
                p={**row, "DB 조회 상태":"FAILED","DB 데이터 타입":"","DB 표본 행수":"","DB 고유값 개수":"","DB NULL 개수":"","DB NULL 비율":"","DB 고유값 비율":"","DB 상위값 JSON":"","DB 생략 고유값 개수":"","DB 조회 오류":"","DB 조회 시간(ms)":""}
                try:
                    parts=str(row["테이블"]).strip().split(".")
                    if len(parts) not in (1,2):
                        raise ValueError("Invalid table")
                    tbl,col=parts[-1].strip(),str(row["컬럼"]).strip()
                    ident(tbl); ident(col)
                    sql=("SELECT TOP (2) c.TABLE_SCHEMA,c.TABLE_NAME,c.COLUMN_NAME,c.DATA_TYPE "
                         "FROM INFORMATION_SCHEMA.COLUMNS c JOIN INFORMATION_SCHEMA.TABLES t "
                         "ON c.TABLE_CATALOG=t.TABLE_CATALOG AND c.TABLE_SCHEMA=t.TABLE_SCHEMA AND c.TABLE_NAME=t.TABLE_NAME "
                         "WHERE t.TABLE_TYPE='BASE TABLE' AND c.TABLE_NAME=? AND c.COLUMN_NAME=?")
                    params=[tbl,col]
                    if len(parts)==2:
                        schema=parts[0].strip(); ident(schema)
                        sql+=" AND c.TABLE_SCHEMA=?"; params.append(schema)
                    hits=cursor.execute(sql,*params).fetchall()
                    if len(hits)!=1:
                        raise ValueError("Missing or ambiguous metadata")
                    schema,tbl,col=map(ident,hits[0][:3])
                    p["DB 데이터 타입"]=str(hits[0][3])
                    query=f"SELECT v, COUNT_BIG(*) FROM (SELECT TOP ({n}) {col} AS v FROM {schema}.{tbl}) AS s GROUP BY v"
                    groups=cursor.execute(query).fetchall()
                    count=sum(int(g[1]) for g in groups)
                    nulls=sum(int(g[1]) for g in groups if g[0] is None)
                    nonnull=[(str(g[0]),int(g[1])) for g in groups if g[0] is not None]
                    nonnull.sort(key=lambda x:(-x[1],x[0]))
                    if any(len(v)>32767 for v,f in nonnull):
                        raise ValueError("Value exceeds Excel cell limit")
                    top=json.dumps([{"value":v[:300],"frequency":f,"truncated":len(v)>300} for v,f in nonnull[:20]],ensure_ascii=False)
                    if len(top)>32767:
                        raise ValueError("Profile JSON exceeds Excel limit")
                    p.update({"DB 조회 상태":"SUCCESS","DB 표본 행수":count,"DB 고유값 개수":len(nonnull),"DB NULL 개수":nulls,
                              "DB NULL 비율":nulls/count if count else "", "DB 고유값 비율":len(nonnull)/(count-nulls) if count>nulls else "",
                              "DB 상위값 JSON":top,"DB 생략 고유값 개수":max(0,len(nonnull)-20)})
                    values.extend({"No":row["No"],"데이터값":v,"빈도":f,"SQL NULL":"N"} for v,f in nonnull)
                    if nulls:
                        values.append({"No":row["No"],"데이터값":"","빈도":nulls,"SQL NULL":"Y"})
                except Exception as e:
                    p["DB 조회 상태"]="FAILED"
                    p["DB 조회 오류"]=err(e)
                    values=[]
                p["DB 조회 시간(ms)"]=round((time.monotonic()-start)*1000,3)
                payload=encoded({"ordinal":i,"profile":p,"values":values})+"\n"
                checkpoint_fp.write(payload.encode("utf-8"))
                checkpoint_fp.flush()
                pending_sync+=1
                if pending_sync>=100:
                    sync_start=time.monotonic()
                    os.fsync(checkpoint_fp.fileno())
                    pending_sync=0
                    log(f"CHECKPOINT SYNC candidate={i} ms={(time.monotonic()-sync_start)*1000:.3f}")
                done=i
                success+=p["DB 조회 상태"]=="SUCCESS"
                log(f"candidate {i}/{len(df)} {p['DB 조회 상태']} {p['DB 조회 시간(ms)']}ms {p['DB 조회 오류']}")
        finally:
            try:
                if checkpoint_fp is not None:
                    try:
                        checkpoint_fp.flush()
                        os.fsync(checkpoint_fp.fileno())
                    finally:
                        checkpoint_fp.close()
            finally:
                try:
                    if cursor is not None:
                        try: cursor.close()
                        except Exception: pass
                    if conn is not None:
                        try: conn.close()
                        except Exception: pass
                finally:
                    try:
                        if log_fp is not None:
                            log_fp.close()
                            log_fp=None
                    finally:
                        lock.unlink(missing_ok=True)
        log(f"END checkpoint complete success={success} failed={done-success}")
        self.status=str(folder)
        return DataFrame([{"실행폴더":str(folder),"전체":done,"성공":success,"실패":done-success,"식별키 공란 제외":len(omitted),"로그":str(folder/"progress.log")}])
