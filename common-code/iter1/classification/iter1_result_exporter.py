# ITER1: Batch Result Merger.Table -> Result Exporter.Source Table
# One xlsx: Trial_1~3, 보류대상, 오류대상. Existing ITER0 exporter unchanged.
import time
from pathlib import Path
from uuid import uuid4
import pandas as pd
from lfx.custom import Component
from lfx.io import DataFrameInput, StrInput, Output
from lfx.schema import DataFrame

class Iter1ResultExporter(Component):
    display_name="ITER1 Result Exporter"
    description="Save three trials, hold and error results in one workbook"
    name="Iter1ResultExporter"
    inputs=[
        DataFrameInput(name="source_table",display_name="Source Table",required=True),
        StrInput(name="output_directory",display_name="Output Directory",value="./ITER1_prepared"),
    ]
    outputs=[Output(name="saved_results",display_name="Saved Results",method="save")]
    def save(self)->DataFrame:
        from openpyxl import Workbook, load_workbook
        from openpyxl.cell import WriteOnlyCell
        from openpyxl.utils import get_column_letter
        import re
        start=time.monotonic()
        df=pd.DataFrame(self.source_table).fillna("").copy()
        def find(name):
            hits=[c for c in df.columns if "".join(str(c).split()).casefold()=="".join(name.split()).casefold()]
            if len(hits)!=1: raise ValueError("Required header: "+name)
            return hits[0]
        decision,error,db,trial,no=map(find,["공통코드 여부","검증오류","DB 조회 상태","trial","No"])
        if df.empty: raise ValueError("Empty results")
        if not df[trial].astype(str).str.strip().str.fullmatch(r"[123](?:\.0+)?").all():
            raise ValueError("Trial must be 1, 2 or 3")
        df[trial]=df[trial].astype(float).astype(int)
        ids=df[no].astype(str).str.strip()
        if ids.eq("").any() or pd.DataFrame({"trial":df[trial],"No":ids}).duplicated().any():
            raise ValueError("Blank or duplicate Trial/No")
        groups=[df.loc[df[trial]==i] for i in (1,2,3)]
        sets=[set(g[no].astype(str).str.strip()) for g in groups]
        if not sets[0] or not sets[0]==sets[1]==sets[2]:
            raise ValueError("Trial No sets differ; check source and merger")
        invalid=df[error].astype(str).str.strip().ne("") | ~df[decision].isin(["Y","N","보류"])
        db_fail=df[db].ne("SUCCESS")
        holds=df.loc[~invalid & df[decision].eq("보류")]
        errors=df.loc[invalid | db_fail]
        folder=Path(str(self.output_directory).strip().strip(chr(34))).expanduser().resolve()
        folder.mkdir(parents=True,exist_ok=True)
        path=folder/"04_ITER1_판별결과.xlsx"
        if path.exists(): raise FileExistsError("Output exists; back up or use a new Output Directory")
        wb=Workbook(write_only=True)
        frames=[(f"Trial_{i}",g) for i,g in enumerate(groups,1)]+[("보류대상",holds),("오류대상",errors)]
        def append(ws,row):
            cells=[]
            for v in row:
                if not isinstance(v,(str,int,float,bool)): v=str(v)
                if isinstance(v,str):
                    if len(v)>32767: raise ValueError("Excel cell limit exceeded")
                    c=WriteOnlyCell(ws,value=v);c.data_type="s";cells.append(c)
                else: cells.append(v)
            ws.append(cells)
        for title,frame in frames:
            if len(frame)>1048575: raise ValueError("Excel row limit exceeded")
            ws=wb.create_sheet(title);ws.freeze_panes="A2"
            append(ws,[str(c) for c in frame.columns])
            for row in frame.itertuples(index=False,name=None): append(ws,row)
            ws.auto_filter.ref=f"A1:{get_column_letter(len(frame.columns))}{len(frame)+1}"
        made=False
        try:
            with path.open("xb") as fp:
                made=True;wb.save(fp)
            check=load_workbook(path,read_only=True)
            try:
                if check.sheetnames!=[title for title,_ in frames]: raise ValueError("Workbook verification failed")
            finally: check.close()
        except Exception:
            if made: path.unlink(missing_ok=True)
            raise
        finally: wb.close()
        msg=f"rows={len(df)} holds={len(holds)} technical_errors={len(errors)} seconds={time.monotonic()-start:.2f}"
        logdir=folder/"logs";logdir.mkdir(exist_ok=True)
        (logdir/("iter1_export_"+uuid4().hex[:8]+".log")).write_text(msg+"\n",encoding="utf-8")
        self.status=msg
        return DataFrame([{"경로":str(path),"전체":len(df),"보류":len(holds),"오류":len(errors)}])
