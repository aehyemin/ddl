# 2026-12-16: Batch Result Merger.Table -> Result Exporter.Source Table.
# Saved Results 실행 시 final_result, hold_result, error_result 및 로그 저장.
# write_only 스트리밍 저장으로 대량 행 처리. 기존 출력 구조 유지.
# 기존 Trial Splitter는 final_result.xlsx 입력. 원본 판정은 db_profiled.xlsx에 보존.
import time
from pathlib import Path
from uuid import uuid4
from datetime import datetime
import pandas as pd
from lfx.custom import Component
from lfx.io import DataFrameInput, StrInput, Output
from lfx.schema import DataFrame

class ResultExporter(Component):
    display_name="Result Exporter"
    description="Save full, hold and technical error results"
    name="ResultExporter"
    inputs=[
        DataFrameInput(name="source_table",display_name="Source Table",required=True),
        StrInput(name="output_directory",display_name="Output Directory",value="./judge_results"),
    ]
    outputs=[Output(name="saved_results",display_name="Saved Results",method="save")]
    def save(self)->DataFrame:
        from openpyxl import Workbook
        start=time.monotonic()
        df=pd.DataFrame(self.source_table).fillna("")
        def find(name):
            hits=[c for c in df.columns if "".join(str(c).split()).casefold()=="".join(name.split()).casefold()]
            if len(hits)!=1: raise ValueError("Required header: "+name)
            return hits[0]
        decision,error,db,trial,no=map(find,["공통코드 여부","검증오류","DB 조회 상태","trial","No"])
        if df.empty or df.duplicated([trial,no]).any():
            raise ValueError("Empty results or duplicate trial/No")
        invalid=df[error].astype(str).str.strip().ne("") | ~df[decision].isin(["Y","N","보류"])
        db_fail=df[db].ne("SUCCESS")
        holds=df.loc[~invalid & df[decision].eq("보류")]
        errors=df.loc[invalid | db_fail]
        folder=Path(self.output_directory).expanduser().resolve()/(datetime.now().strftime("%Y%m%d_%H%M%S")+"_"+uuid4().hex[:8])
        folder.mkdir(parents=True)
        def save_book(frame,name):
            wb=Workbook(write_only=True)
            ws=wb.create_sheet("Sheet")
            ws.freeze_panes="A2"
            from openpyxl.cell import WriteOnlyCell
            from openpyxl.utils import get_column_letter
            def append(row):
                cells=[]
                for v in row:
                    if not isinstance(v,(str,int,float,bool)):
                        v=str(v)
                    if isinstance(v,str):
                        if len(v)>32767:
                            raise ValueError("Excel cell limit exceeded")
                        c=WriteOnlyCell(ws,value=v)
                        c.data_type="s"
                        cells.append(c)
                    else:
                        cells.append(v)
                ws.append(cells)
            append([str(c) for c in frame.columns])
            for row in frame.itertuples(index=False,name=None):
                append(row)
            ws.auto_filter.ref=f"A1:{get_column_letter(len(frame.columns))}{len(frame)+1}"
            path=folder/name
            temp=folder/(path.stem+".tmp.xlsx")
            wb.save(temp)
            return temp,path
        items=[save_book(frame,name) for frame,name in [(df,"final_result.xlsx"),(holds,"hold_result.xlsx"),(errors,"error_result.xlsx")]]
        for temp,path in items: temp.replace(path)
        msg=f"rows={len(df)} holds={len(holds)} technical_errors={len(errors)} seconds={time.monotonic()-start:.2f}"
        (folder/"progress.log").write_text(msg+"\n",encoding="utf-8")
        self.status=msg
        return DataFrame([{"경로":str(folder),"전체":len(df),"보류":len(holds),"오류":len(errors)}])
