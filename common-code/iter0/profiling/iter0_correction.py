# Iter0 correction: use the completed retry result directory. Output: corrected_v1/result.
# Input rules: system/old_table/new_table and system/table/old_column/new_column.
# Only for the verified batch of 5043 successes, 8 table fixes, 1 column fix and 5 exclusions.
import json
import hashlib
import os
import re
import time
from pathlib import Path
from collections import Counter
from contextlib import contextmanager
from lfx.custom import Component
from lfx.io import SecretStrInput, StrInput, IntInput, Output
from lfx.schema import DataFrame

def encoded(obj):
    return json.dumps(obj,ensure_ascii=False,default=str,allow_nan=False,separators=(",",":"))

def digest(obj):
    return hashlib.sha256(encoded(obj).encode("utf-8")).hexdigest()

def iter0_db_schema(value):
    # Resolve only for DB lookups. Keep the original Excel system in the result.
    raw = str(value or "").strip()
    name = "".join(raw.split()).upper()
    if name in ("LIMS1", "LIMS1.0", "LIMS_1.0"):
        return "LIMS"
    if name == "LIMS":
        raise ValueError("기존 통합 02 대신 LIMS1/LIMS2 분리 02를 사용하세요.")
    if name in ("LIMS2", "LIMS2.0", "LIMS_2.0"):
        return "LIMS2"
    aliases = {
        "ERP": "SAP", "ERP(SAP)": "SAP", "SAP(ERP)": "SAP",
        "ESH(SHEPORTAL)": "ESH", "SHEPORTAL": "ESH", "SHEPORTAL(안전포탈)": "ESH",
        "LAS(법무)": "LAS", "LAS(법무시스템)": "LAS",
        "SCP(SBLCLIENTPORTAL)": "SCP", "CRM": "SFDC",
    }
    if name in ("BCMS","BSCM","CAMS","CRMS","EAM","EQUIS","MDM","SAP","SCP","SRM","SFDC","LAS","ESH"):
        return name
    return aliases.get(name, raw)


def ident(s):
    return "[" + str(s).replace("]", "]]") + "]"

class RetryReason(Exception):
    pass

@contextmanager
def worker_lock(path):
    # Permanent file: do not delete, rename or replace while any worker may exist.
    with path.open("a+b") as f:
        if os.name == "nt":
            import msvcrt
            f.seek(0)
            try:
                msvcrt.locking(f.fileno(),msvcrt.LK_NBLCK,1)
            except OSError:
                raise RuntimeError("Retry worker still active; do not delete retry.lock") from None
            try:
                yield
            finally:
                f.seek(0)
                msvcrt.locking(f.fileno(),msvcrt.LK_UNLCK,1)
        else:
            import fcntl
            try:
                fcntl.flock(f.fileno(),fcntl.LOCK_EX|fcntl.LOCK_NB)
            except OSError:
                raise RuntimeError("Retry worker still active; do not delete retry.lock") from None
            try:
                yield
            finally:
                fcntl.flock(f.fileno(),fcntl.LOCK_UN)

def atomic_json(path,obj):
    temp=path.with_name(path.name+".tmp")
    with temp.open("w",encoding="utf-8") as f:
        f.write(encoded(obj))
        f.flush()
        os.fsync(f.fileno())
    temp.replace(path)

def load_records(path):
    with path.open("rb") as f:
        for raw in f:
            if not raw.endswith(b"\n"):
                raise ValueError("Incomplete source checkpoint")
            yield json.loads(raw)

def source_fields(record,headers):
    return {k:record["profile"][k] for k in headers}

def declared_length(base_type, max_length):
    n = int(max_length)
    if n == -1:
        return "MAX"
    return n // 2 if str(base_type).lower() in ("nchar", "nvarchar") else n

class DBCorrectionProfiler(Component):
    display_name="Iter0 DB Correction Profiler"
    description="Correct 8 table references and 1 column, exclude the 5 other failed rows, and retry 9"
    name="Iter0DBCorrectionProfiler"
    inputs=[
        StrInput(name="profile_directory",display_name="Profile Directory",required=True),
        StrInput(name="table_fix",display_name="Table Fix",required=True),
        StrInput(name="column_fix",display_name="Column Fix",required=True),
        StrInput(name="exclude_nos",display_name="Exclude Nos (optional)",required=False,value=""),
        SecretStrInput(name="connection_string",display_name="DB Connection String",required=True),
        IntInput(name="timeout_seconds",display_name="Query Timeout Seconds",value=30),
    ]
    outputs=[Output(name="saved_profile",display_name="Saved Profile",method="run")]

    def run(self) -> DataFrame:
        import pyodbc
        src=Path(str(self.profile_directory).strip().strip('"')).expanduser().resolve()
        if (src/"active.lock").exists():
            raise RuntimeError("Source active.lock exists; verify source worker stopped")
        manifest=json.loads((src/"manifest.json").read_text(encoding="utf-8"))
        excluded=json.loads((src/"excluded.json").read_text(encoding="utf-8"))
        original=list(load_records(src/"profiles.jsonl"))
        headers=manifest["source_headers"]
        n=int(manifest["sample_size"])
        timeout=int(self.timeout_seconds)
        if manifest.get("iter0_mapping")!=2 or manifest["version"]!=1 or manifest.get("schema_policy")!="iter1_v1" or not 1<=n<=500 or not 1<=timeout<=120:
            raise ValueError("Invalid manifest or timeout")
        if len(original)!=manifest["candidate_count"] or len(excluded)!=manifest["excluded_count"]:
            raise ValueError("Source count mismatch")
        source=[source_fields(obj,headers) for obj in original]
        # Recovery serializes JSON with sorted keys. Restore original header order
        # for excluded rows too, including the original appended exclusion reason.
        excluded_headers=[*headers,"제외 사유"]
        excluded_for_hash=[{k:row[k] for k in excluded_headers} for row in excluded]
        if digest({"source":source,"excluded":excluded_for_hash,"sample_size":n})!=manifest["fingerprint"]:
            raise ValueError("Source fingerprint mismatch")
        for i,obj in enumerate(original,1):
            if obj["ordinal"]!=i or obj["profile"]["DB 조회 상태"] not in ("SUCCESS","FAILED"):
                raise ValueError("Source checkpoint invalid")
        def rule(text,size):
            parts=[v.strip() for v in text.split("/")]
            if len(parts)!=size or not all(parts):
                raise ValueError("Table Fix: system/old/new, Column Fix: system/table/old/new")
            return parts
        a,b,c=rule(self.table_fix,3)
        d,e,f,g=rule(self.column_fix,4)
        def norm(value):
            return str(value).strip().casefold()
        if norm(a)!="equis" or norm(d)!="mdm" or norm(b)==norm(c) or norm(f)==norm(g):
            raise ValueError("Check system and correction names")
        if len(original)!=5057 or excluded or sum(o["profile"]["DB 조회 상태"]=="SUCCESS" for o in original)!=5043:
            raise ValueError("Expected 5057 rows including 5043 successes")
        previous=Counter()
        excluded_errors={}
        changes=[]
        kept=[]
        keys=set()
        ids=set()
        counts=Counter()
        for obj in original:
            p=obj["profile"]
            no=str(p["No"]).strip()
            if not no or no in ids:
                raise ValueError("Invalid or duplicate No")
            ids.add(no)
            def key():
                return tuple(norm(p[k]) for k in ("시스템","테이블","컬럼"))
            if p["DB 조회 상태"]=="FAILED":
                reason=str(p.get("DB 조회 오류") or "UNKNOWN").strip().upper()
                previous[reason]+=1
                before=[p[k] for k in ("시스템","테이블","컬럼")]
                sys,tbl,col=key()
                if (sys,tbl)==(norm(a),norm(b)):
                    p["테이블"]=c
                    action="table"
                elif (sys,tbl,col)==(norm(d),norm(e),norm(f)):
                    p["컬럼"]=g
                    action="column"
                else:
                    action="exclude"
                    excluded_errors[no]=reason
                counts[action]+=1
                changes.append({"original_error":reason,"No":no,"action":action,"before":before,
                                "after":None if action=="exclude" else [p[k] for k in ("시스템","테이블","컬럼")]})
                if action=="exclude":
                    continue
            if key() in keys:
                raise ValueError("Duplicate key after correction. Check No "+no)
            keys.add(key())
            obj["ordinal"]=len(kept)+1
            kept.append(obj)
        if counts!=Counter(table=8,column=1,exclude=5):
            raise ValueError("Expected table 8, column 1, exclude 5. Found "+str(dict(counts)))
        # Match corrections by source keys. Never silently drop unrelated failures.
        supplied=set(filter(None,re.split(r"[,;\s]+",str(getattr(self,"exclude_nos","") or "").strip())))
        expected=set(excluded_errors)
        unknown={no:reason for no,reason in excluded_errors.items()
                 if reason not in {"TABLE_NOT_FOUND_OR_NOT_VISIBLE","COLUMN_NOT_FOUND_OR_NOT_VISIBLE"}}
        if (supplied and supplied!=expected) or (unknown and not supplied):
            raise ValueError("제외 후보 No와 오류: "+encoded(excluded_errors)+
                             " / 신규 5건과 일치하는 경우에만 Exclude Nos에 5개 No를 쉼표로 입력하세요.")
        self._previous_errors=dict(previous)
        original=kept
        failed=[obj for obj in original if obj["profile"]["DB 조회 상태"]=="FAILED"]
        source=[source_fields(obj,headers) for obj in original]
        manifest=dict(manifest,candidate_count=len(original),
                      fingerprint=digest({"source":source,"excluded":[],"sample_size":n}))
        source_digest=digest({"manifest":manifest,"records":original,"changes":changes})
        work=src/"corrected_v1"
        work.mkdir(exist_ok=True)
        with worker_lock(work/"retry.lock"):
            audit=work/"corrections.json"
            if audit.exists() and json.loads(audit.read_text(encoding="utf-8"))!=changes:
                raise ValueError("Correction rules differ from prior run")
            if not audit.exists():
                atomic_json(audit,changes)
            return self._retry(pyodbc,work,manifest,excluded,original,failed,headers,n,timeout,source_digest)

    def _retry(self,pyodbc,work,manifest,excluded,original,failed,headers,n,timeout,source_digest):
        started=time.monotonic()
        def log(msg):
            with (work/"progress.log").open("a",encoding="utf-8") as f:
                f.write(f"+{time.monotonic()-started:.3f}s {msg}\n")
        meta=work/"retry_manifest.json"
        checkpoint=work/"retry.jsonl"
        if meta.exists():
            if json.loads(meta.read_text(encoding="utf-8"))!={"source_digest":source_digest,"version":1}:
                raise ValueError("Retry source mismatch")
        else:
            if checkpoint.exists():
                raise ValueError("Retry manifest missing")
            atomic_json(meta,{"source_digest":source_digest,"version":1})
        done=[]
        with checkpoint.open("a+b") as f:
            f.seek(0)
            while True:
                offset=f.tell()
                raw=f.readline()
                if not raw:
                    break
                if not raw.endswith(b"\n"):
                    f.truncate(offset)
                    f.flush()
                    os.fsync(f.fileno())
                    break
                obj=json.loads(raw)
                if len(done)>=len(failed) or obj["ordinal"]!=failed[len(done)]["ordinal"] or source_fields(obj,headers)!=source_fields(failed[len(done)],headers):
                    raise ValueError("Retry checkpoint mismatch")
                if obj["profile"]["DB 조회 상태"] not in ("SUCCESS","FAILED"):
                    raise ValueError("Retry status mismatch")
                done.append(obj)
        log(f"START retry={len(failed)} resume={len(done)} sample={n} schema=iter0 split")
        secret=self.connection_string
        if hasattr(secret,"get_secret_value"):
            secret=secret.get_secret_value()
        conn=cursor=None
        def err(e):
            if isinstance(e,RetryReason):
                return str(e)
            state=str(e.args[0]) if isinstance(e,pyodbc.Error) and e.args else ""
            return type(e).__name__+(" SQLSTATE="+state if re.fullmatch(r"[A-Z0-9]{5}",state) else "")
        try:
            if len(done)<len(failed):
                try:
                    if secret.strip().lower().startswith("mssql+pyodbc://"):
                        from sqlalchemy import create_engine
                        engine=create_engine(secret)
                        try:
                            args,kwargs=engine.dialect.create_connect_args(engine.url)
                            kwargs.update(timeout=timeout,autocommit=True)
                            conn=pyodbc.connect(*args,**kwargs)
                        finally:
                            engine.dispose()
                    else:
                        conn=pyodbc.connect(secret,timeout=timeout,autocommit=True)
                    conn.timeout=timeout
                    cursor=conn.cursor()
                    identity=cursor.execute("SELECT CAST(SERVERPROPERTY('ServerName') AS nvarchar(128)), DB_NAME()").fetchone()
                    if not manifest.get("db_identity") or digest(list(identity))!=manifest["db_identity"]:
                        raise RetryReason("DB_TARGET_MISMATCH")
                except Exception as e:
                    raise RuntimeError("Connection failed: "+err(e)) from None
                with checkpoint.open("ab") as fp:
                    pending=0
                    try:
                        for old in failed[len(done):]:
                            row=source_fields(old,headers)
                            i=old["ordinal"]
                            start=time.monotonic()
                            values=[]
                            p={**row,"DB 조회 상태":"FAILED","DB 데이터 타입":"","DB 데이터 길이":"","DB 표본 행수":"","DB 고유값 개수":"","DB NULL 개수":"","DB NULL 비율":"","DB 고유값 비율":"","DB 상위값 JSON":"","DB 생략 고유값 개수":"","DB 조회 오류":"","DB 조회 시간(ms)":""}
                            object_type=""
                            try:
                                parts=str(row["테이블"]).strip().rsplit(".",1)
                                col=str(row["컬럼"]).strip()
                                if len(parts) not in (1,2) or not all(x.strip() for x in parts) or not col:
                                    raise RetryReason("INVALID_IDENTIFIER")
                                system_name=str(row["시스템"]).strip()
                                schema_name=iter0_db_schema(system_name)
                                if not schema_name:
                                    raise RetryReason("INVALID_IDENTIFIER")
                                if len(parts)==2 and parts[0].strip().casefold()!=schema_name.casefold():
                                    raise RetryReason("SOURCE_SCHEMA_CONFLICT")
                                tbl=parts[-1].strip()
                                sql=("SELECT s.name,o.name,o.type FROM sys.objects o JOIN sys.schemas s ON s.schema_id=o.schema_id "
                                     "WHERE o.type IN ('U','V') AND o.name=?")
                                sql+=" AND s.name=?"
                                params=[tbl,schema_name]
                                tables=cursor.execute(sql,*params).fetchall()
                                if not tables:
                                    raise RetryReason("TABLE_NOT_FOUND_OR_NOT_VISIBLE")
                                sql=("SELECT TOP (2) s.name,o.name,c.name,t.name,o.type,TYPE_NAME(c.system_type_id),c.max_length FROM sys.objects o "
                                     "JOIN sys.schemas s ON s.schema_id=o.schema_id "
                                     "JOIN sys.columns c ON c.object_id=o.object_id "
                                     "JOIN sys.types t ON t.user_type_id=c.user_type_id "
                                     "WHERE o.type IN ('U','V') AND o.name=? AND c.name=?")
                                sql+=" AND s.name=?"
                                params=[tbl,col,schema_name]
                                hits=cursor.execute(sql,*params).fetchall()
                                if not hits:
                                    raise RetryReason("COLUMN_NOT_FOUND_OR_NOT_VISIBLE")
                                if len(hits)!=1:
                                    raise RetryReason("AMBIGUOUS_METADATA")
                                schema,tbl,col=map(ident,hits[0][:3])
                                p["DB 데이터 타입"]=str(hits[0][3])
                                p["DB 데이터 길이"]=declared_length(hits[0][5],hits[0][6])
                                object_type=str(hits[0][4])
                                query=f"SELECT v, COUNT_BIG(*) FROM (SELECT TOP ({n}) {col} AS v FROM {schema}.{tbl}) AS s GROUP BY v"
                                groups=cursor.execute(query).fetchall()
                                count=sum(int(g[1]) for g in groups)
                                nulls=sum(int(g[1]) for g in groups if g[0] is None)
                                nonnull=[(str(g[0]),int(g[1])) for g in groups if g[0] is not None]
                                nonnull.sort(key=lambda x:(-x[1],x[0]))
                                if any(len(v)>32767 for v,f in nonnull):
                                    raise RetryReason("VALUE_TOO_LONG")
                                top=json.dumps([{"value":v[:300],"frequency":f,"truncated":len(v)>300} for v,f in nonnull[:20]],ensure_ascii=False)
                                if len(top)>32767:
                                    raise RetryReason("PROFILE_JSON_TOO_LONG")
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
                            obj={"ordinal":i,"profile":p,"values":values,"retry_object_type":object_type}
                            fp.write((encoded(obj)+"\n").encode("utf-8"))
                            fp.flush()
                            done.append(obj)
                            pending+=1
                            if pending>=100:
                                os.fsync(fp.fileno())
                                pending=0
                            log(f"retry {len(done)}/{len(failed)} ordinal={i} {p['DB 조회 상태']} {p['DB 조회 오류']}")
                    finally:
                        fp.flush()
                        os.fsync(fp.fileno())
        finally:
            if cursor is not None:
                try: cursor.close()
                except Exception: pass
            if conn is not None:
                try: conn.close()
                except Exception: pass
        if len(done)!=len(failed):
            raise RuntimeError("Retry incomplete")
        replacement={obj["ordinal"]:obj for obj in done}
        merged=[replacement.get(obj["ordinal"],obj) for obj in original]
        errors=Counter(obj["profile"]["DB 조회 오류"] for obj in merged if obj["profile"]["DB 조회 상태"]=="FAILED")
        success=sum(obj["profile"]["DB 조회 상태"]=="SUCCESS" for obj in merged)
        report={"original_errors":self._previous_errors,"total":len(merged),"success":success,"failed":len(merged)-success,"retry_count":len(done),"retry_success":sum(obj["profile"]["DB 조회 상태"]=="SUCCESS" for obj in done),"error_counts":dict(errors),"view_retry_count":sum(obj.get("retry_object_type")=="V" for obj in done)}
        result=work/"result"
        result.mkdir(exist_ok=True)
        atomic_json(result/"manifest.json",manifest)
        atomic_json(result/"excluded.json",excluded)
        temp=result/"profiles.jsonl.tmp"
        with temp.open("wb") as f:
            for obj in merged:
                f.write((encoded({"ordinal":obj["ordinal"],"profile":obj["profile"],"values":obj["values"]})+"\n").encode("utf-8"))
            f.flush()
            os.fsync(f.fileno())
        temp.replace(result/"profiles.jsonl")
        atomic_json(result/"retry_report.json",report)
        log("END "+encoded(report))
        self.status=str(result)
        return DataFrame([{"실행폴더":str(result),"전체":len(merged),"성공":success,"실패":len(merged)-success,"재조회 성공":report["retry_success"],"기존 실패 사유":encoded(self._previous_errors),"오류 집계":encoded(dict(errors))}])
