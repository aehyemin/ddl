"""Source 폴더의 2번 시트 전체 차수 취합. 원본을 변경하지 않는다.
python 2026-12-23_source_merge_v2.py "Source" "01_ITER1_수집대상테이블_v8.xlsx"
동일 시스템·테이블·컬럼에 회색이 하나라도 있으면 버전 통합 전에 전부 제외.
--targets-only: 지정한 테이블과 허용 버전만 전체 차수에서 취합하고 검토본을 작성한다.
두 번째 인자 생략 시 전체 취합과 원본 검토본만 작성. --output은 새 폴더.
"""
from copy import copy
from contextlib import closing
from datetime import date, datetime, timezone
from itertools import groupby
from tempfile import TemporaryDirectory
from openpyxl.cell import WriteOnlyCell
from openpyxl.comments import Comment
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

def blank(x):
    return x is None or isinstance(x, str) and not x.strip()

def equal_value(x):
    if isinstance(x, (datetime, date)):
        return x.isoformat()
    return str(x).strip()

def parse_modified(value):
    if blank(value):
        return None
    if isinstance(value, datetime):
        dt = value
    elif isinstance(value, date):
        dt = datetime.combine(value, datetime.min.time())
    else:
        raw = str(value).strip()
        # Deliberately do not guess month/day order.
        if not re.match(r"^\d{4}[-/.]\d{1,2}[-/.]\d{1,2}", raw):
            return None
        raw = re.sub(r"^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})",
                     lambda m: f"{int(m[1]):04d}-{int(m[2]):02d}-{int(m[3]):02d}", raw)
        try:
            dt = datetime.fromisoformat(raw)
        except ValueError:
            return None
    if dt.tzinfo is not None:
        dt = dt.astimezone(timezone.utc).replace(tzinfo=None)
    return dt

def comparable(r, f):
    v = r[f]
    if blank(v):
        return ""
    if f in ("Table 설명", "Column 설명"):
        # 비교에만 사용. 원본 작성 문자열 및 결과값을 바꾸지 않는다.
        value=unicodedata.normalize("NFC",str(v)).replace("\u200b","").replace("\ufeff","")
        return re.sub(r"\s+"," ",value).strip()
    if f in ("Create Date", "Modifiy Date"):
        dt = parse_modified(v)
        if dt is not None:
            return dt.isoformat()
    return equal_value(v)

def table_description_votes(grouped):
    # 테이블별 실제 원본 파일 1개당 최대 1표. 파일 내 설명 충돌은 기권하되 분모에는 포함.
    tables = defaultdict(lambda: defaultdict(dict))
    for key,rows in grouped.items():
        for r in rows:
            value=comparable(r,"Table 설명")
            if value:
                file_id=r.get("원본경로",r["원본파일"])
                tables[key[:2]][file_id].setdefault(value,r)
    results, audit = {}, []
    for key,files in tables.items():
        tally=Counter()
        sources=defaultdict(list)
        all_values=set()
        for path,values in files.items():
            all_values.update(values)
            if len(values)==1:
                value, r=next(iter(values.items()))
                tally[value]+=1
                sources[value].append(r)
        total=len(files)
        abstain=sum(len(values)!=1 for values in files.values())
        winner,count=tally.most_common(1)[0] if tally else ("",0)
        majority = bool(winner and count*2>total)
        result={"winner":winner if majority else "", "count":count if majority else 0,
                "total":total,"abstain":abstain,
                "source":sources[winner][0] if majority else None}
        results[key]=result
        if len(all_values)>1:
            for value in sorted(all_values):
                audit.append({"Schema":key[0],"Table":key[1],"설명 비교값":value,
                              "득표":tally[value],"비공란 파일수":total,"파일 내 충돌 기권":abstain,
                              "과반수": "Y" if majority and winner==value else "N",
                              "득표 원본파일":", ".join(r["원본파일"] for r in sources[value])})
    return results,audit

def merge_records(records, case_sensitive=False):
    # DB Create/Modify Date는 담당자 작성일이 아니므로 내용 비교 및 채택 기준에서 제외.
    grouped = defaultdict(list)
    for r in records:
        key = tuple(str(r[f]).strip() for f in KEYS)
        if not case_sensitive:
            key = tuple(v.casefold() for v in key)
        grouped[key].append(r)
    votes, vote_audit = table_description_votes(grouped)
    clean, conflicts, duplicates, provenance = [], [], [], []
    conflict_keys = unresolved = supplemented = date_keys = resolved_table_desc = majority_resolved = 0
    date_fields = ("Create Date", "Modifiy Date")
    content_fields = [f for f in FIELDS if f not in (*KEYS,"Iteration",*date_fields)]
    # 작성 충실도는 Data Type까지의 컬럼 단위 작성정보만 비교. 뒤의 선택/타입별 메타정보는 점수에서 제외.
    priority_fields = ("Column 순서", "Column 설명", "Data Type")
    for key, rows in grouped.items():
        vote=votes.get(key[:2],{})
        vote_scope="테이블"
        if not vote.get("winner"):
            # 다른 컬럼의 설명과 혼재하여 테이블 단위 투표가 기권된 경우,
            # 동일 컬럼 내 원본별 1표로 과반수 확인.
            local_votes,_=table_description_votes({key:rows})
            local_vote=local_votes.get(key[:2],{})
            if local_vote.get("winner"):
                vote=local_vote
                vote_scope="컬럼"
        majority_used=False
        # 값이 가장 많이 채워진 원본 행을 대표로 사용. 동률은 입력 순서.
        rep = max(range(len(rows)),key=lambda i:sum(bool(comparable(rows[i],f)) for f in priority_fields))
        order = [rep]+[i for i in range(len(rows)) if i!=rep]
        combined = {f: rows[rep][f] for f in KEYS}
        combined["Iteration"] = " / ".join(dict.fromkeys(text(r["Iteration"]) for r in rows if text(r["Iteration"])))
        used = defaultdict(list)
        used[rep].extend(KEYS)
        difference, unresolved_fields, fill_fields, date_difference, auto_fields = [], [], [], [], []
        # Table 설명만 채운 행보다 실제 컬럼 메타데이터를 작성한 행을 우선한다.
        # Data Type이 없더라도 유일하게 가장 많은 핵심 컬럼정보가 작성된 행은 우선 채택 가능.
        scores = [sum(bool(comparable(r,f)) for f in priority_fields) for r in rows]
        high = max(scores)
        best = [i for i,score in enumerate(scores) if score==high]
        # 최고 작성 충실도 행이 여러 개여도 모두 같은 비공란 Table 설명이면 채택.
        best_table_desc={comparable(rows[i],"Table 설명") for i in best}
        authoritative = best[0] if high>0 and len(best_table_desc)==1 and "" not in best_table_desc else None
        for f in content_fields:
            present = [i for i in order if comparable(rows[i],f)!=""]
            if not present:
                combined[f] = None
                continue
            if len({comparable(rows[i],f) for i in present}) > 1:
                difference.append(f)
                if f == "Table 설명" and authoritative is not None and authoritative in present:
                    combined[f] = rows[authoritative][f]
                    used[authoritative].append(f)
                    auto_fields.append(f)
                    continue
                if f == "Table 설명" and vote.get("winner"):
                    chosen = next((i for i in present if comparable(rows[i],f)==vote["winner"]),None)
                    if chosen is not None:
                        combined[f]=rows[chosen][f]
                        used[chosen].append(f)
                    else:
                        # Table 설명은 테이블 수준 속성. 과반수 원본의 실제 값과 위치를 기록.
                        combined[f]=vote["source"][f]
                    majority_used=True
                    auto_fields.append(f)
                    continue
                unresolved_fields.append(f)
                combined[f] = None
                continue
            if len(present) < len(rows):
                fill_fields.append(f)
            chosen = present[0]
            combined[f] = rows[chosen][f]
            used[chosen].append(f)
        for f in date_fields:
            present = [i for i in order if not blank(rows[i][f])]
            if len({comparable(rows[i],f) for i in present})>1:
                date_difference.append(f)
            # 대표 행의 날짜를 우선 보존, 공란인 경우 첫 번째 비공란 원본 날짜 사용.
            if present:
                combined[f] = rows[present[0]][f]
                used[present[0]].append(f)
            else:
                combined[f] = None
        if date_difference:
            date_keys += 1
        if difference:
            conflict_keys += 1
        if auto_fields:
            resolved_table_desc += 1
        if majority_used:
            majority_resolved += 1
        if unresolved_fields:
            unresolved += 1
            reason = "서로 다른 비공란 작성값: 수동검토"
        else:
            clean.append(combined)
            reason = (f"Table 설명 {vote_scope} 단위 원본 파일 과반수 채택" if majority_used else
                      "작성 완료 행의 Table 설명 우선 채택" if auto_fields else
                      "공란 보완" if fill_fields else
                      "동일 내용 중복" if len(rows)>1 else "단일 행")
        if fill_fields:
            supplemented += 1
        for i,r in enumerate(rows):
            status = "미확정" if unresolved_fields else "채택/보완" if used[i] else "미채택"
            tracking = {"처리상태":status,"처리사유":reason,
                        "충돌컬럼":", ".join(difference),
                        "미확정컬럼":", ".join(unresolved_fields),
                        "자동해결컬럼":", ".join(auto_fields),
                        "작성충실도":scores[i],
                        "다수결채택": "Y" if majority_used else "",
                        "다수결범위": vote_scope if majority_used else "",
                        "Table설명_과반수득표":f"{vote.get('count',0)}/{vote.get('total',0)}" if vote.get("winner") else "",
                        "다수결설명출처":(f"{vote['source']['원본파일']} / {vote['source']['원본시트']} / {vote['source']['원본행']}행" if majority_used else ""),
                        "충돌값_원문표기":"; ".join(f"{f}={repr(r[f])[:1000]}" for f in difference),
                        "충돌값_비교표기":"; ".join(f"{f}={repr(comparable(r,f))[:1000]}" for f in difference),
                        "공란보완컬럼":", ".join(fill_fields),
                        "날짜차이컬럼":", ".join(date_difference),
                        "채택값출처컬럼":", ".join(used[i]) if not unresolved_fields else ""}
            provenance.append({**{f:r[f] for f in KEYS},
                               **{f:r[f] for f in ("원본파일","원본시트","원본행")},
                               **tracking})
            if len(rows)>1:
                duplicates.append({**r,**tracking})
            if difference:
                conflicts.append({**r,**tracking})
    return clean, conflicts, duplicates, provenance, len(grouped), conflict_keys, unresolved, supplemented, date_keys, resolved_table_desc, majority_resolved, vote_audit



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


def put(ws,values):
    cells=[]
    for v in values:
        if v=="":
            cells.append(None)
        elif isinstance(v,str):
            if len(v)>32767: raise ValueError(f"{ws.title} 셀 길이 초과")
            cell=WriteOnlyCell(ws,value=v)
            cell.data_type="s"
            cells.append(cell)
        else: cells.append(v)
    ws.append(cells)


def tab(wb,title,heads):
    ws=wb.create_sheet(title)
    ws.freeze_panes="B2"
    for i,name in enumerate(heads,1):
        ws.column_dimensions[letter(i)].width=36 if name in ("원본파일","Column 설명","사유","Table 설명","검토사유") else 19
    cells=[]
    for v in heads:
        cell=WriteOnlyCell(ws,value=v)
        cell.font=Font(bold=True,color="FFFFFF")
        cell.fill=PatternFill("solid",fgColor="1F485F")
        cells.append(cell)
    ws.append(cells)
    return ws


def copy_source(files,db,num,dest,stamps):
    # 행을 압축해 옮기므로 원본 수식은 계산된 표시값을 쓰고 수식 원문은 메모에 보존한다.
    book=Workbook(write_only=True)
    index=tab(book,"01_검토목록",["검토시트","복사행","Schema","Table","Column","검토사유","배경","원본파일","원본시트","원본행"])
    total=0
    for k,path in enumerate(files,1):
        todo=defaultdict(set)
        for i,why in db.execute("SELECT n,why FROM flags WHERE f=?",(path.name,)):
            todo[i].add(why)
        if not todo: continue
        if stamp(path)!=stamps[path.name]:
            raise ValueError(f"실행 중 원본 변경: {path.name}")
        print(f"원본 복사 {path.name} / {len(todo):,}행",flush=True)
        with closing(load_workbook(path,data_only=True)) as src:
            ws=src.worksheets[num-1]
            h,*_=headers(ws)
            palette=theme_palette(src)
            last=max((j for (i,j),cell in ws._cells.items() if cell.value is not None),default=ws.max_column)
            if last>16380: raise ValueError(f"{path.name} 원본 열 수 초과")
            styles={}
            def clone(old):
                cell=WriteOnlyCell(new,value=old.value)
                if isinstance(old.value,str) and old.data_type!="e": cell.data_type="s"
                if old.has_style:
                    sid=old.style_id
                    if sid not in styles:
                        cell.font=copy(old.font)
                        cell.fill=copy(old.fill)
                        cell.border=copy(old.border)
                        cell.alignment=copy(old.alignment)
                        cell.number_format=old.number_format
                        cell.protection=copy(old.protection)
                        rgb=resolve(old.fill,palette,src._colors)[1]
                        if rgb:
                            cell.fill=PatternFill("solid",fgColor="FF"+rgb)
                        styles[sid]=copy(cell._style)
                    cell._style=styles[sid]
                if getattr(old,"comment",None):
                    cell.comment=copy(old.comment)
                return cell
            new=book.create_sheet(f"원본_{k:03d}")
            new.freeze_panes=f"A{h+1}"
            for key,dim in ws.column_dimensions.items():
                for j in range(dim.min or 1,min(last,dim.max or 1)+1):
                    new.column_dimensions[letter(j)].width=dim.width
            for j,width in enumerate([18,48,36,24],last+1):
                new.column_dimensions[letter(j)].width=width
            anchors={}
            for rg in ws.merged_cells.ranges:
                if rg.min_col==rg.max_col and rg.max_row>h:
                    for i in range(max(h+1,rg.min_row+1),rg.max_row+1):
                        if i in todo: anchors[i,rg.min_col]=rg.min_row
                elif rg.max_row<=h:
                    new.merged_cells.add(str(rg))
            lookup={i:(s,t,c,kind) for i,s,t,c,kind in db.execute(
                "SELECT n,schema0,tbl,col,kind FROM raw WHERE f=?",(path.name,)) if i in todo}
            formulas={}
            with closing(load_workbook(path,read_only=True,data_only=False)) as original:
                for i,row in enumerate(original.worksheets[num-1].iter_rows(max_row=max(todo),max_col=last),1):
                    if i<=h or i in todo:
                        for j,x in enumerate(row,1):
                            if x.data_type=="f": formulas[i,j]=str(x.value)
            for destrow,i in enumerate([*range(1,h+1),*sorted(todo)],1):
                if ws.row_dimensions.get(i) and ws.row_dimensions[i].height:
                    new.row_dimensions[destrow].height=ws.row_dimensions[i].height
                cells=[]
                for j in range(1,last+1):
                    orig_i=anchors.get((i,j),i)
                    old=ws.cell(orig_i,j)
                    cell=clone(old)
                    if (orig_i,j) in formulas:
                        body=formulas[orig_i,j]
                        if cell.value is None:
                            cell.value=body
                            cell.data_type="s"
                        cell.comment=Comment("원본 수식 "+body+("\n"+cell.comment.text if cell.comment else ""),"Source")
                    cells.append(cell)
                if i==h:
                    extra=["원본행","검토사유","원본파일","원본시트"]
                elif i>h:
                    why=" / ".join(sorted(todo[i]))
                    s,t,c,kind=lookup[i]
                    put(index,[new.title,destrow,s,t,c,why,kind,path.name,ws.title,i])
                    extra=[i,why,path.name,ws.title]
                    total+=1
                else: extra=[]
                for v in extra:
                    x=WriteOnlyCell(new,value=v)
                    if isinstance(v,str): x.data_type="s"
                    cells.append(x)
                new.append(cells)
            new.auto_filter.ref=f"A{h}:{letter(last+4)}{h+len(todo)}"
        del ws,src,lookup,original,old,row,x
        gc.collect()
    index.auto_filter.ref=f"A1:J{total+1}"
    book.save(dest)
    print(f"검토 원본 {total:,}행",flush=True)


def targets(path):
    if not path: return {}
    with closing(load_workbook(path,read_only=True,data_only=True)) as wb:
        rules={text(r[0]).casefold():r[1:3] for r in wb["07_LIMS버전별판정"].iter_rows(min_row=2,values_only=True)}
        out={}
        for s,t,*_ in wb["02_최종수집대상"].iter_rows(min_row=2,values_only=True):
            if not text(t): continue
            sys,key=canonical(s),text(t).casefold()
            if sys in ("LIMS1","LIMS2"):
                names=[v for v,b in zip(("LIMS2","LIMS1"),reversed(rules[key])) if b=="대상"]
            else: names=[sys]
            if not names or (sys,key) in out: raise ValueError(f"중복 또는 버전 판정 확인: {sys} {t}")
            out[sys,key]=(text(t),names)
        if not out: raise ValueError("v8 수집 대상이 비어 있습니다.")
        return out


def stamp(path):
    info=path.stat()
    return info.st_size,info.st_mtime_ns


def match(db,plan,folder):
    wb=Workbook(write_only=True)
    first=tab(wb,"01_조회대상",["No","시스템","테이블","컬럼","Column 설명","DB 스키마","Data Type","Max Length"])
    status=tab(wb,"02_테이블대조",["시스템","테이블","허용 버전","선정 수","미확정 수","사유"])
    issues=tab(wb,"03_확인필요",["시스템","테이블","컬럼","사유"])
    selected_mixed=tab(wb,"04_대상색상충돌",["시스템","테이블","컬럼","원본파일","원본시트","원본행","감지결과"])
    extra=tab(wb,"05_회색충돌제외키",["시스템","테이블","컬럼","회색 행 수","추가 제외 비회색 행 수"])
    mixedkeys=set()
    n=missing=blocked=0
    for (sys,t),(name,versions) in plan.items():
        used=set()
        before=n
        unresolved=0
        notes=[]
        for v in versions:
            for col,label,grays,others in db.execute(
                    "SELECT c,label,grays,others FROM mixed WHERE s=? AND t=? ORDER BY c",(v,t)):
                if (v,t,col) not in mixedkeys:
                    put(extra,[v,name,label,grays,others])
                    mixedkeys.add((v,t,col))
            for col,raw_col,f,ws,line,kind in db.execute(
                    "SELECT raw.c,col,f,ws,n,kind FROM mixed JOIN raw USING(s,t,c) WHERE raw.s=? AND raw.t=? AND valid=1 ORDER BY raw.c,f,n",(v,t)):
                put(selected_mixed,[v,name,raw_col,f,ws,line,kind])
            rows=db.execute("SELECT c,rec FROM merged WHERE s=? AND t=? ORDER BY c",(v,t)).fetchall()
            if not rows:
                seen=db.execute("SELECT count(*) FROM raw WHERE s=? AND t=? AND valid=1",(v,t)).fetchone()[0]
                msg=v+(" 회색 기준으로 전 키 제외" if seen else " Source 미매칭")
                notes.append(msg)
                put(issues,[v,name,"",msg])
            for c,raw in rows:
                if c in used: continue
                used.add(c)
                if raw is None:
                    put(issues,[v,name,c,"미확정 충돌 / 원본 확인"])
                    unresolved+=1
                    continue
                r=json.loads(raw)
                n+=1
                # 표시용 LIMS1과 실제 DB 스키마 LIMS를 구분한다.
                put(first,[n,v,name,r["Column"],r["Column 설명"],"LIMS" if v=="LIMS1" else v,r["Data Type"],r["Max Length"]])
        if n==before: missing+=1
        if unresolved: notes.append(f"미확정 {unresolved}개")
        if notes:
            print("[대조]",sys,name," / ".join(notes),flush=True)
        blocked+=unresolved
        put(status,[sys,name," / ".join(versions),n-before,unresolved," / ".join(notes)])
    first.auto_filter.ref=f"A1:H{n+1}"
    print(f"수집 대상 중 회색 충돌로 제외 {len(mixedkeys):,}키 (버전 통합 전)")
    extra.auto_filter.ref=f"A1:E{len(mixedkeys)+1}"
    wb.save(folder/"02_ITER1_조회대상.xlsx")
    print(f"테이블 {len(plan)} / 선정 컬럼 {n:,} / 선정 0건 테이블 {missing} / 미확정 {blocked}")


def run(db,files,num,plan,folder,targets_only=False):
    allowed=None
    if targets_only:
        if not plan: raise ValueError("수집 대상 목록 필요")
        allowed={(v,t) for (_,t),(_,versions) in plan.items() for v in versions}
        print(f"대상 한정 취합 / {len(plan):,}개 테이블 / 전체 차수",flush=True)
    db.executescript("""
    CREATE TABLE raw(s,t,c,schema0,tbl,col,f,ws,n,kind,gray,valid,rec);
    CREATE TABLE flags(f,n,why);
    CREATE TABLE merged(s,t,c,rec);
    """)
    stamps={p.name:stamp(p) for p in files}
    stats=[]
    for idx,path in enumerate(files,1):
        print(f"[{idx}/{len(files)}] {path.name} 읽는 중",flush=True)
        stats.append(scan(path,num,db,allowed))
        db.commit()
        gc.collect()
    db.executescript("""
    CREATE INDEX bykey ON raw(s,t,c);
    CREATE INDEX byfile ON raw(f,n);
    CREATE TABLE mixed AS SELECT s,t,c,min(col) AS label,sum(gray) AS grays,count(*)-sum(gray) AS others FROM raw WHERE valid=1 GROUP BY s,t,c HAVING min(gray)<>max(gray);
    CREATE INDEX mixedlookup ON mixed(s,t,c);
    INSERT INTO flags SELECT f,n,'색상 충돌' FROM mixed JOIN raw USING(s,t,c) WHERE valid=1;
    """)
    wb=Workbook(write_only=True)
    summary=tab(wb,"01_취합요약",["항목","건수"])
    result=tab(wb,"02_취합결과",FIELDS)
    conflict=tab(wb,"03_충돌검토",[*KEYS,"원본파일","원본행","미확정컬럼","충돌컬럼","처리사유","충돌값_원문표기"])
    prov=tab(wb,"04_채택이력",[*KEYS,"원본파일","원본시트","원본행","처리상태","처리사유","채택값출처컬럼"])
    excluded=tab(wb,"05_회색제외",["Schema","Table","Column","원본파일","원본시트","원본행","감지결과"])
    mixed=tab(wb,"06_색상충돌",["Schema","Table","Column","원본파일","원본시트","원본행","감지결과"])
    info=tab(wb,"07_파일별집계",["파일","시트","전체","전체 회색","일부 회색","주의"])
    for row in stats: put(info,row)
    fields="schema0,tbl,col,f,ws,n,kind"
    for row in db.execute(f"SELECT {fields} FROM raw WHERE gray=1"): put(excluded,row)
    for row in db.execute(f"SELECT {fields} FROM mixed JOIN raw USING(s,t,c) WHERE valid=1 ORDER BY s,t,c,f,n"): put(mixed,row)
    additional=db.execute("SELECT coalesce(sum(others),0) FROM mixed").fetchone()[0]
    cursor=db.execute("""SELECT s,t,tbl,col,f,ws,n,rec FROM raw WHERE valid=1 AND gray=0
        AND NOT EXISTS (SELECT 1 FROM mixed m WHERE m.s=raw.s AND m.t=raw.t AND m.c=raw.c)
        ORDER BY s,t,c,rowid""")
    kept=unique=good=pending=0
    print("회색 포함 키 전체 제외 후 테이블별 취합 중",flush=True)
    next_log=10000
    for idx,((sy,t),rows) in enumerate(groupby(cursor,key=lambda r:r[:2]),1):
        items=[]
        for _,_,table,col,f,ws,n,data in rows:
            v=json.loads(data)
            r={x:v.get(x,"") for x in FIELDS}
            r.update({"Schema":sy,"Table":table,"Column":col,"원본파일":f,"원본행":n,"원본시트":ws})
            items.append(r)
        clean,conflicts,_,history,count,_,unresolved,*_=merge_records(items)
        kept+=len(items)
        unique+=count
        pending+=unresolved
        good+=len(clean)
        for r in clean:
            put(result,[r[x] for x in FIELDS])
            db.execute("INSERT INTO merged VALUES(?,?,?,?)",(sy,t,r["Column"].casefold(),json.dumps(r,ensure_ascii=False)))
        unknown=set()
        for r in conflicts:
            if r["미확정컬럼"]: unknown.add(r["Column"].casefold())
            put(conflict,[r[x] for x in (*KEYS,"원본파일","원본행","미확정컬럼","충돌컬럼","처리사유","충돌값_원문표기")])
            db.execute("INSERT INTO flags VALUES(?,?,?)",(r["원본파일"],r["원본행"],"작성값 충돌 "+r["충돌컬럼"]))
        for col in unknown:
            db.execute("INSERT INTO merged VALUES(?,?,?,NULL)",(sy,t,col))
        if len(unknown)!=unresolved: raise ValueError("미확정 집계 불일치")
        for r in history:
            put(prov,[r[x] for x in (*KEYS,"원본파일","원본시트","원본행","처리상태","처리사유","채택값출처컬럼")])
        if idx%200==0 or kept>=next_log:
            print(f"{idx}개 테이블 / 처리 {kept:,}행 / 취합 {good:,}개",flush=True)
            next_log=kept+10000
    total,grey,bad=db.execute("SELECT count(*),coalesce(sum(gray),0),count(CASE WHEN gray=0 AND valid=0 THEN 1 END) FROM raw").fetchone()
    if total!=grey+additional+bad+kept or unique!=good+pending: raise ValueError("취합 건수 불일치")
    metrics=[("대상 테이블 원본" if targets_only else "전체 원본",total),("회색 원본 행",grey),("충돌로 추가 제외한 비회색 행",additional),("회색 키 제외 후",total-grey-additional),("비회색 키 오류",bad),
             ("중복 제거 행",kept-unique),("고유키",unique),("미확정",pending),("취합 완료",good),
             ("색상 충돌 키(시스템명 정규화 후)",db.execute("SELECT count(*) FROM mixed").fetchone()[0])]
    for row in metrics:
        put(summary,row)
        print(*row,flush=True)
    print("취합 파일 저장 중",flush=True)
    wb.save(folder/("Source_대상취합.xlsx" if targets_only else "Source_전체취합.xlsx"))
    db.executescript("CREATE INDEX matchkey ON merged(s,t,c); CREATE INDEX byflag ON flags(f,n);")
    if plan: match(db,plan,folder)
    copy_source(files,db,num,folder/"Source_검토원본.xlsx",stamps)


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source",type=Path)
    parser.add_argument("targets",nargs="?",type=Path)
    parser.add_argument("--sheet",type=int,default=2)
    parser.add_argument("--output",type=Path,default=Path("ITER1_Source_result"))
    parser.add_argument("--targets-only",action="store_true",help="전체 차수에서 대상 시스템·테이블만 취합 및 검토")
    args=parser.parse_args()
    if args.targets_only and not args.targets:
        parser.error("--targets-only 사용 시 수집 대상 파일 필요")
    dest=args.output.resolve()
    if dest.exists() or args.sheet<1:
        parser.error("새 출력 폴더와 1 이상의 시트 번호가 필요합니다.")
    plan=targets(args.targets)
    paths=sorted(args.source.iterdir()) if args.source.is_dir() else [args.source]
    files=[p for p in paths if p.is_file() and p.suffix.lower() in (".xlsx",".xlsm")
           and not p.name.startswith("~$") and (not args.targets or p.resolve()!=args.targets.resolve())]
    if not files: parser.error("Source 전용 폴더에 xlsx 또는 xlsm이 없습니다.")
    dest.parent.mkdir(parents=True,exist_ok=True)
    with TemporaryDirectory(dir=dest.parent) as tmp:
        folder=Path(tmp)/"out"
        folder.mkdir()
        with closing(sqlite3.connect(Path(tmp)/"source.db")) as db:
            run(db,files,args.sheet,plan,folder,args.targets_only)
        for f in folder.glob("*.xlsx"):
            with closing(load_workbook(f,read_only=True)) as check:
                if not check.sheetnames: raise ValueError(f.name)
        folder.rename(dest)
    print(dest)


if __name__=="__main__":
    main()
