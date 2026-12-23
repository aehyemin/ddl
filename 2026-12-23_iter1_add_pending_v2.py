"""지정한 고객 원본 2번 시트에서 02 조회대상 미확정 16건을 찾아 백업 후 추가."""
import shutil
import time
from tempfile import TemporaryDirectory
from contextlib import closing
import json
import sqlite3
import unicodedata
import gc
import argparse
import colorsys
import re
from collections import Counter, defaultdict
from pathlib import Path
from xml.etree import ElementTree as ET
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as letter
from openpyxl.utils.cell import range_boundaries


def text(v):
    return "" if v is None else str(v).strip()


def norm(v):
    return re.sub(r"[\s_\u200b\ufeff]+","",text(v)).casefold()


def headers(ws):
    aliases=[{"schema","schemaname","스키마","시스템","시스템명"},
             {"table","tablename","테이블","테이블명"},
             {"column","columnname","컬럼","컬럼명","칼럼","칼럼명"},
             {"비고","remark","remarks"}]
    for n,row in enumerate(ws.iter_rows(max_row=min(ws.max_row,80),values_only=True),1):
        cells=[norm(v) for v in row]
        hits=[[j for j,v in enumerate(cells,1) if v in names] for names in aliases]
        if all(hits):
            if any(len(a)!=1 for a in hits):
                raise ValueError(f"{n}행 Schema/Table/Column/비고 헤더 중복")
            schema,start,col,end=[a[0] for a in hits]
            if not start<col<end:
                raise ValueError(f"{n}행 Table, Column, 비고 순서 확인 필요")
            return n,schema,start,col,end
    raise ValueError("첫 80행에서 Schema, Table, Column, 비고 헤더를 확인하세요.")


def theme_palette(wb):
    if not wb.loaded_theme:
        return {}
    scheme=ET.fromstring(wb.loaded_theme).find(".//{*}clrScheme")
    if scheme is None:
        return {}
    names=["lt1","dk1","lt2","dk2"]+["accent"+str(i) for i in range(1,7)]+["hlink","folHlink"]
    palette={}
    for i,key in enumerate(names):
        node=scheme.find("{*}"+key)
        if node is not None and len(node):
            palette[i]=node[0].get("lastClr") or node[0].get("val")
    return palette


def resolve(fill,palette,indexed):
    if not hasattr(fill,"patternType"):
        return "확인","", "그라데이션"
    if not fill.patternType:
        return "무색","", "채우기 없음"
    if fill.patternType!="solid":
        return "확인","",str(fill.patternType)
    c=fill.fgColor
    raw=None
    if c.type=="rgb":
        raw=c.rgb
    elif c.type=="theme":
        raw=palette.get(c.theme)
    elif c.type=="indexed" and 0<=c.indexed<min(64,len(indexed)):
        raw=indexed[c.indexed]
    tag=f"{c.type}={c.value} tint={c.tint:g}"
    if not raw or not re.fullmatch(r"(?:[0-9A-Fa-f]{2})?[0-9A-Fa-f]{6}",str(raw)):
        return "확인","",tag
    rgb=bytes.fromhex(raw[-6:])
    if c.tint:
        h,l,s=colorsys.rgb_to_hls(*(v/255 for v in rgb))
        l=l*(1+c.tint) if c.tint<0 else l+(1-l)*c.tint
        rgb=bytes(round(255*v) for v in colorsys.hls_to_rgb(h,l,s))
    value=rgb.hex().upper()
    if value=="FFFFFF":
        kind="흰색"
    elif 0<rgb[0]==rgb[1]==rgb[2]:
        kind="회색"
    elif max(rgb)-min(rgb)<=10:
        kind="확인"
    else:
        kind="기타색"
    return kind,value,tag


ALIASES = {
    "CRM":"SFDC", "ERP":"SAP", "ERP(SAP)":"SAP", "SAP(ERP)":"SAP",
    "LAS(법무시스템)":"LAS", "LAS(법무)":"LAS", "SCP(SBLCLIENTPORTAL)":"SCP",
    "SHEPORTAL(안전포탈)":"ESH", "SHEPORTAL":"ESH", "ESH(SHEPORTAL)":"ESH",
    "LIMS(LIMS1.0,LIMS2.0)":"LIMS", "LIMS1.0":"LIMS1", "LIMS2.0":"LIMS2",
    "LIMS_1.0":"LIMS1", "LIMS_2.0":"LIMS2"
}

def canonical(value):
    s=re.sub(r"\s+","",text(value)).upper()
    s=ALIASES.get(s,s)
    return "LIMS1" if s=="LIMS" else s


FIELDS = [
    "Schema", "Table", "Table 설명", "Column 순서", "Column", "Column 설명",
    "Data Type", "Max Length", "Precision", "Scale", "Nullable(Y/N)",
    "Default", "Computed(Y/N)", "Create Date", "Modifiy Date", "비고", "Iteration",
]
KEYS = ("Schema", "Table", "Column")
ALI = {
    "Schema": ("Schema", "Schema Name", "스키마"),
    "Table": ("Table", "Table Name", "테이블"),
    "Column": ("Column", "Column Name", "컬럼"),
    "Column 순서": ("Column 순서", "Column Order", "Ordinal Position"),
    "Max Length": ("Max Length", "Length"),
    "Nullable(Y/N)": ("Nullable(Y/N)", "Nullable"),
    "Computed(Y/N)": ("Computed(Y/N)", "Computed"),
    "Modifiy Date": ("Modifiy Date", "Modify Date", "Modified Date"),
    "Iteration": ("Iteration", "Iter", "Iteration 구분", "Iteration No"),
}

ALI.update({"Column 설명":("Column 설명","컬럼 설명","Column Description","속성명(한글)"),
            "Table 설명":("Table 설명","테이블 설명","Table Description"),
            "Data Type":("Data Type","데이터 타입","테이터 타입"),
            "Nullable(Y/N)":("Nullable(Y/K)","Nullable(Y/N)","Nullable")})


def scan(path,num,db,allowed=None):
    wb=load_workbook(path,data_only=True)
    try:
        if len(wb.worksheets)<num:
            raise ValueError(f"{num}번 시트 없음")
        ws=wb.worksheets[num-1]
        h,s,t,c,e=headers(ws)
        palette=theme_palette(wb)
        cache={}
        anchors={}
        for rg in ws.merged_cells.ranges:
            if rg.max_row<=h:
                continue
            for j in (s,t,c):
                if rg.min_col==rg.max_col==j:
                    for i in range(rg.min_row+1,rg.max_row+1):
                        anchors[i,j]=rg.min_row
        overlays=[]
        for cf in ws.conditional_formatting:
            for rg in cf.sqref.ranges:
                if rg.max_col>=t and rg.min_col<=e:
                    overlays.append((rg.min_row,rg.max_row,"조건부 서식"))
        for tab in ws.tables.values():
            if tab.tableStyleInfo and tab.tableStyleInfo.name:
                left,top,right,bottom=range_boundaries(tab.ref)
                if left<=e and right>=t:
                    overlays.append((top,bottom,"표 스타일"))
        styles={}
        for dim in ws.column_dimensions.values():
            if dim.has_style and dim.min and dim.max:
                for j in range(max(t,dim.min),min(e,dim.max)+1):
                    styles[j]=dim
        def color(cell):
            fid=cell._style.fillId if cell._style else 0
            if fid not in cache:
                cache[fid]=resolve(cell.fill,palette,wb._colors)
            return cache[fid]
        mp={"Schema":s,"Table":t,"Column":c,"비고":e}
        head=[norm(ws.cell(h,j).value) for j in range(1,ws.max_column+1)]
        for name in FIELDS:
            if name in mp: continue
            options={norm(x) for x in ALI.get(name,(name,))}
            hits=[j for j,v in enumerate(head,1) if v in options]
            if len(hits)>1: raise ValueError(f"{path.name}: {name} 헤더 중복")
            if hits: mp[name]=hits[0]
        if "Column 설명" not in mp:
            raise ValueError(f"{path.name}: Column 설명 헤더 확인 필요")
        stat=Counter()
        endrow=ws.max_row
        for i in range(h+1,endrow+1):
            if i%25000==0:
                print(f"  {path.name} {i:,}/{endrow:,}행 확인 중",flush=True)
            def val(j):
                return text(ws.cell(anchors.get((i,j),i),j).value)
            schema,table,col=val(s),val(t),val(c)
            if not col and not any(text(ws.cell(i,j).value) for j in range(t,e+1)):
                continue
            if allowed is not None:
                source_table=table
                if "." in table:
                    prefix,tail=map(str.strip,table.rsplit(".",1))
                    if canonical(prefix)==canonical(schema):
                        source_table=tail
                if (canonical(schema),source_table.casefold()) not in allowed:
                    continue
            stat["전체"]+=1
            warnings={label for a,b,label in overlays if a<=i<=b}
            if not all((schema,table,col)):
                warnings.add("식별키 누락")
            rowstyle=ws.row_dimensions.get(i)
            colors=[]
            for j in range(t,e+1):
                cell=ws.cell(i,j)
                if not cell.has_style:
                    if rowstyle and rowstyle.has_style:
                        cell=rowstyle
                    elif j in styles:
                        cell=styles[j]
                info=color(cell)
                colors.append(info)
            positions=[letter(j) for j,v in enumerate(colors,t) if v[0]=="회색"]
            if any(v[0]=="확인" for v in colors):
                warnings.add("색상 확인")
            if positions:
                kind="전체 회색" if len(positions)==len(colors) else "일부 회색"
            elif warnings:
                kind="확인 필요"
            else:
                kind="회색 없음"
            stat[kind]+=1
            if warnings:
                stat["주의"]+=1
            sy=canonical(schema)
            if "." in table:
                pre,tail=map(str.strip,table.rsplit(".",1))
                if canonical(pre)==sy:
                    table=tail
                else:
                    warnings.add("스키마 불일치")
            valid=bool(sy and table and col and "스키마 불일치" not in warnings)
            if not valid:
                warnings.add("키 확인")
            if kind=="일부 회색": warnings.add(kind)
            data={name:val(j) for name,j in mp.items()} if valid and not positions else {}
            db.execute("INSERT INTO raw VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)",
                       (sy,table.casefold(),col.casefold(),schema,table,col,path.name,ws.title,i,
                        kind,int(bool(positions)),int(valid),json.dumps(data,ensure_ascii=False)))
            for warning in warnings:
                db.execute("INSERT INTO flags VALUES(?,?,?)",(path.name,i,warning))
        print(f"{path.name} 전체 {stat['전체']} / 회색 {stat['전체 회색']+stat['일부 회색']} / 일부 회색 {stat['일부 회색']}",flush=True)
        return [path.name,ws.title,stat["전체"],stat["전체 회색"],stat["일부 회색"],stat["주의"]]
    finally:
        wb.close()


def key(s,t,c,*rest):
    return canonical(s),text(t).casefold(),text(c).casefold()

def add(ws,values):
    ws.append(values)
    for cell in ws[ws.max_row]:
        if isinstance(cell.value,str):
            cell.data_type='s'

def main():
    ap=argparse.ArgumentParser(description=__doc__)

    ap.add_argument("target",type=Path,help="02_ITER1_조회대상.xlsx 경로")
    ap.add_argument("source",type=Path,help="사용자가 지정하는 고객 원본 엑셀 경로")
    ap.add_argument("--sheet",type=int,default=2)
    args=ap.parse_args()
    args.count=16
    out=args.target.resolve()
    if not out.is_file() or not args.source.is_file() or out.samefile(args.source) or args.sheet<1:
        ap.error("서로 다른 조회 대상 파일과 원본 파일, 올바른 시트 번호를 지정하세요")
    before=out.read_bytes()
    from io import BytesIO
    wb=load_workbook(BytesIO(before))
    if "06_미확정추가" in wb.sheetnames: ap.error("이미 추가한 파일입니다.")
    first_count=wb.worksheets[0].max_row
    first,status,issues=[wb[n] for n in ("01_조회대상","02_테이블대조","03_확인필요")]
    pending={key(*r):i for i,r in enumerate(issues.values,1) if r[3]=="미확정 충돌 / 원본 확인"}
    if not pending or len(pending)!=args.count or sum(int(r[4] or 0) for r in list(status.values)[1:])!=args.count:
        ap.error(f"미확정 {len(pending)}건 / 예상 {args.count}건. 02 파일 집계 확인")
    blocked={key(*r) for r in wb["05_회색충돌제외키"].values}
    def merged(k):
        return ("LIMS" if k[0] in ("LIMS1","LIMS2") else k[0],*k[1:])
    seen={merged(key(*r[1:4])) for r in first.iter_rows(min_row=2,values_only=True)}

    file=args.source.name
    data={}
    with closing(sqlite3.connect(":memory:")) as db:
        db.executescript("CREATE TABLE raw(s,t,c,schema0,tbl,col,f,ws,n,kind,gray,valid,rec); CREATE TABLE flags(f,n,why);")
        scan(args.source,args.sheet,db,{k[:2] for k in pending})
        for sy,t,c,row,col,gray,rec in db.execute("SELECT s,t,c,n,col,gray,rec FROM raw WHERE valid=1 ORDER BY n"):
            k=(sy,t,c)
            if k not in pending: continue
            if gray:
                blocked.add(k)
                continue
            fields=json.loads(rec)
            data.setdefault(k,(row,col,fields["Column 설명"],fields.get("Data Type",""),fields.get("Max Length","")))
    bad=[k for k in pending if k in blocked or k not in data or merged(k) in seen]
    if bad:
        for k in bad: print("회색 제외" if k in blocked else "누락" if k not in data else "중복",*k)
        ap.error("16건 전체를 추가할 수 없어 기존 파일을 유지합니다.")
    audit=wb.create_sheet("06_미확정추가")
    add(audit,["No","시스템","테이블","컬럼","Column 설명","원본파일","원본행","검토사항"])
    no=max([int(c.value) for c in first["A"][1:]] or [0])
    for k,i in pending.items():
        if merged(k) in seen or k in blocked or k not in data: ap.error(f"중복 또는 제외·누락 {k}")
        seen.add(merged(k))
        s,t,c=k
        matches=[r for r in status.iter_rows(min_row=2) if text(r[1].value).casefold()==t and s in text(r[2].value).split(" / ")]
        if len(matches)!=1: ap.error(f"허용 버전 확인 {k}")
        r=matches[0]
        r[3].value+=1
        r[4].value-=1
        r[5].value=re.sub(r"미확정 \d+개",f"미확정 {r[4].value}개",text(r[5].value))
        row,col,desc,dtype,length=data[k]
        no+=1
        values=[no,s,r[1].value,col,desc]
        add(first,values+["LIMS" if s=="LIMS1" else s,dtype,length])
        add(audit,values+[file,row,"설명 공란" if not desc else "단일 출처 채택"])
        issues.cell(i,4).value="조회 추가 / 06_미확정추가 참조"
        print(no,s,r[1].value,col,row)
    if any(r[4] for r in list(status.values)[1:]): ap.error("테이블별 집계 불일치")
    first.auto_filter.ref=f"A1:H{first.max_row}"
    audit.freeze_panes="A2"
    for letter in "BCDEFGH": audit.column_dimensions[letter].width=30

    with TemporaryDirectory(dir=out.parent) as tmp:
        saved=Path(tmp)/out.name
        wb.save(saved)
        with closing(load_workbook(saved,read_only=True)) as check:
            if check.worksheets[0].max_row!=first_count+16 or check["06_미확정추가"].max_row!=17:
                ap.error("저장 검증 실패")
        if out.read_bytes()!=before: ap.error("실행 중 대상 파일이 변경되어 중단합니다.")
        backup=out.with_name(out.stem+"_백업_"+str(time.time_ns())+".xlsx")
        with backup.open("xb") as fp: fp.write(before)
        print("백업",backup)
        saved.replace(out)
    print("추가 16건 / 최종",first.max_row-1,out)

if __name__=="__main__":
    main()
