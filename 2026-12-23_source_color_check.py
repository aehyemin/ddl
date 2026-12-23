"""고객 Source 전체 차수의 회색 표시 사전 검토. DB 연결이나 원본 수정 없음.
python 2026-12-23_source_color_check.py "Source" --output "Source_색상검토.xlsx"
필요 패키지: openpyxl. 기본 2번 시트, Table~비고 양 끝 포함.
"""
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


def append(ws,values):
    if ws._current_row>=1048576:
        raise ValueError(f"{ws.title} 시트 행 한도 초과. 파일을 나눠 실행하세요.")
    ws.append(values)
    for i,v in enumerate(values,1):
        if isinstance(v,str):
            ws.cell(ws._current_row,i).data_type="s"


def sheet(wb,title,labels,widths):
    ws=wb.create_sheet(title)
    append(ws,labels)
    ws.freeze_panes="D2"
    for j,width in enumerate(widths,1):
        ws.column_dimensions[letter(j)].width=width
        c=ws.cell(1,j)
        c.font=Font(color="FFFFFF",bold=True)
        c.fill=PatternFill("solid",fgColor="1F485F")
        c.alignment=Alignment(vertical="center")
    ws.row_dimensions[1].height=23
    return ws


def scan(path,num,grey,review,keys,counts,examples):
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
        stat=Counter()
        for i in range(h+1,ws.max_row+1):
            def val(j):
                return text(ws.cell(anchors.get((i,j),i),j).value)
            schema,table,col=val(s),val(t),val(c)
            if not col and not any(text(ws.cell(i,j).value) for j in range(t,e+1)):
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
                counts[info]+=1
                examples.setdefault(info,f"{path.name} / {ws.title} / {letter(j)}{i}")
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
            if schema and table and col:
                key=tuple(x.casefold() for x in (schema,table,col))
                keys[key].append((bool(positions),[schema,table,col,kind,path.name,ws.title,i]))
            if not positions and not warnings:
                continue
            swatches=sorted({v[1] for v in colors if v[0]=="회색"})
            record=[schema,table,col,kind,path.name,ws.title,i,len(positions),len(colors),
                    ", ".join(positions)," / ".join(swatches)," / ".join(sorted(warnings))]
            if positions:
                append(grey,record)
                grey.cell(grey._current_row,11).fill=PatternFill("solid",fgColor="FF"+swatches[0])
                if int(swatches[0][:2],16)<125:
                    grey.cell(grey._current_row,11).font=Font(color="FFFFFF")
                if kind=="일부 회색":
                    grey.cell(grey._current_row,4).fill=PatternFill("solid",fgColor="FFE29B")
            if warnings:
                append(review,record)
        print(f"{path.name} / {ws.title} / 검사 {letter(t)}~{letter(e)} / 전체 {stat['전체']} / 전체 회색 {stat['전체 회색']} / 일부 회색 {stat['일부 회색']} / 주의 {stat['주의']}",flush=True)
        return [path.name,ws.title,h,letter(t)+"~"+letter(e)]+[stat[k] for k in ("전체","전체 회색","일부 회색","확인 필요","회색 없음","주의")]
    finally:
        wb.close()


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source",type=Path)
    parser.add_argument("--output",type=Path,default=Path("Source_색상검토.xlsx"))
    parser.add_argument("--sheet",type=int,default=2)
    args=parser.parse_args()
    out=args.output
    if out.exists() or out.suffix.lower()!=".xlsx" or args.sheet<1:
        parser.error("새 .xlsx 출력 경로와 1 이상의 시트 번호가 필요합니다.")
    files=sorted(args.source.iterdir()) if args.source.is_dir() else [args.source]
    files=[f for f in files if f.is_file() and f.suffix.lower() in (".xlsx",".xlsm") and not f.name.startswith("~$")]
    if not files:
        parser.error("고객 Source 전용 폴더 또는 원본 xlsx 파일을 지정하세요.")
    wb=Workbook()
    wb.remove(wb.active)
    summary=sheet(wb,"01_파일별집계",["원본파일","시트","헤더행","검사열","전체","전체 회색","일부 회색","회색 미검출 확인필요","회색 없음","주의(중복포함)"],[38,26,12,14,14,16,16,29,15,24])
    fields=["Schema","Table","Column","감지결과","원본파일","원본시트","원본행","회색 셀 수","검사 셀 수","회색 열","회색 RGB","주의사항"]
    widths=[18,32,32,18,38,24,12,15,15,42,25,40]
    grey=sheet(wb,"02_회색감지",fields,widths)
    review=sheet(wb,"03_확인필요",fields,widths)
    conflicts=sheet(wb,"04_색상충돌",fields[:7],widths[:7])
    chart=sheet(wb,"05_색상별집계",["판정","색상 예시","RGB","원본 색상 정보","셀 수","원본 예시"],[16,16,18,36,16,60])
    keys=defaultdict(list)
    counts=Counter()
    examples={}
    rows=[]
    for path in files:
        try:
            row=scan(path,args.sheet,grey,review,keys,counts,examples)
        except Exception as err:
            raise ValueError(f"{path.name} 검사 실패: {err}") from err
        append(summary,row)
        rows.append(row)
    sums=[sum(x[j] for x in rows) for j in range(4,10)]
    append(summary,["합계","","",""]+sums)
    clashes=0
    for group in keys.values():
        if len({g for g,_ in group})>1:
            clashes+=1
            for _,rec in group:
                append(conflicts,rec)
    for info,n in counts.most_common():
        kind,rgb,tag=info
        append(chart,[kind,"",rgb,tag,n,examples[info]])
        if rgb:
            chart.cell(chart._current_row,2).fill=PatternFill("solid",fgColor="FF"+rgb)
    for ws in wb:
        ws.auto_filter.ref=ws.dimensions
    out.parent.mkdir(parents=True,exist_ok=True)
    with out.open("xb") as stream:
        wb.save(stream)
    print(f"총 {sums[0]}행 / 회색 감지 {sums[1]+sums[2]}행 / 주의 {sums[5]}행 / 색상충돌 {clashes}키")
    print(out.resolve())


if __name__=="__main__":
    main()
