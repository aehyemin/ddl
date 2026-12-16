# 2026-12-16: 전체 후보 MSSQL TOP 500 프로파일링. LLM 호출 없음.
# Read Excel.Table -> DB Profiler.Source Table -> Saved Profile 실행.
# 원본 10개 컬럼 보존, Profile 시트 1 및 Values 시트 2 저장.
# 승인된 단일 DB의 입력만 사용. 시스템명은 스키마로 자동 간주하지 않음.
# 스키마 미지정 시 유일한 물리 테이블/컬럼만 허용. 읽기 전용 계정 필수.
# TOP 표본은 전체 분포를 보장하지 않음. 전체 그룹은 Values에 보존.
import json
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

def write_safe(frame, ws):
    def append(values):
        ws.append(values)
        for cell in ws[ws.max_row]:
            if cell.data_type == "f":
                cell.data_type = "s"
    append([str(c) for c in frame.columns])
    for row in frame.itertuples(index=False, name=None):
        vals = []
        for v in row:
            if v is None or pd.isna(v):
                v = None
            elif not isinstance(v, (str, int, float, bool)):
                v = str(v)
            if isinstance(v, str) and len(v) > 32767:
                raise ValueError("Excel cell limit exceeded")
            vals.append(v)
        append(vals)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

class DBProfiler(Component):
    display_name = "DB Profiler"
    description = "Profile all candidate columns and save reusable workbook"
    name = "DBProfiler"
    inputs = [
        DataFrameInput(name="source_table", display_name="Source Table", required=True),
        SecretStrInput(name="connection_string", display_name="DB Connection String", required=True),
        IntInput(name="sample_size", display_name="Sample Size", value=500),
        IntInput(name="timeout_seconds", display_name="Query Timeout Seconds", value=30),
        StrInput(name="output_directory", display_name="Output Directory", value="./db_profile_results"),
    ]
    outputs = [Output(name="saved_profile", display_name="Saved Profile", method="run")]

    def run(self) -> DataFrame:
        import pyodbc
        from openpyxl import Workbook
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
        folder = Path(self.output_directory).expanduser().resolve() / (datetime.now().strftime("%Y%m%d_%H%M%S")+"_"+uuid4().hex[:8])
        folder.mkdir(parents=True)
        started = time.monotonic()
        def log(s):
            with (folder/"progress.log").open("a",encoding="utf-8") as f:
                f.write(f"+{time.monotonic()-started:.3f}s {s}\n")
        def err(e):
            state = str(e.args[0]) if isinstance(e,pyodbc.Error) and e.args else ""
            return type(e).__name__ + (" SQLSTATE="+state if re.fullmatch(r"[A-Z0-9]{5}",state) else "")
        secret = self.connection_string
        if hasattr(secret,"get_secret_value"):
            secret=secret.get_secret_value()
        conn=None
        cursor=None
        profiles=[]
        values=[]
        log(f"START {len(df)} candidates; excluded blank source keys={len(excluded)}")
        try:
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
            except Exception as e:
                log("CONNECTION FAILED "+err(e))
                raise RuntimeError("DB connection failed: "+err(e)) from None
            log("CONNECTION OK")
            for i,row in enumerate(df.to_dict("records"),1):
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
                    p["DB 조회 오류"]=err(e)
                p["DB 조회 시간(ms)"]=round((time.monotonic()-start)*1000,3)
                profiles.append(p)
                log(f"candidate {i}/{len(df)} {p['DB 조회 상태']} {p['DB 조회 시간(ms)']}ms {p['DB 조회 오류']}")
        finally:
            if cursor is not None:
                try: cursor.close()
                except Exception: pass
            if conn is not None:
                try: conn.close()
                except Exception: pass
        wb=Workbook()
        wb.active.title="Profile"
        write_safe(pd.DataFrame(profiles),wb.active)
        write_safe(pd.DataFrame(values,columns=["No","데이터값","빈도","SQL NULL"]),wb.create_sheet("Values"))
        write_safe(excluded,wb.create_sheet("Excluded"))
        path=folder/"db_profiled.xlsx"
        temp=folder/"db_profiled.tmp.xlsx"
        wb.save(temp); temp.replace(path)
        success=sum(p["DB 조회 상태"]=="SUCCESS" for p in profiles)
        log(f"END success={success} failed={len(profiles)-success}")
        self.status=str(path)
        return DataFrame([{"파일":str(path),"전체":len(profiles),"성공":success,"실패":len(profiles)-success,"식별키 공란 제외":len(excluded),"로그":str(folder/"progress.log")}])
