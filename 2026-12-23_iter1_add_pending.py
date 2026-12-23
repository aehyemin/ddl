"""v2 결과 폴더에서 미확정 키 전부를 단일 출처로 추가한다. 원본은 유지."""
import argparse
import re
from pathlib import Path
from collections import defaultdict
from contextlib import closing
from openpyxl import load_workbook
def text(v):
    return "" if v is None else str(v).strip()


def norm(v):
    return re.sub(r"[\s_\u200b\ufeff]+","",text(v)).casefold()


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



def key(s,t,c,*rest):
    return canonical(s),text(t).casefold(),text(c).casefold()

def add(ws,values):
    ws.append(values)
    for cell in ws[ws.max_row]:
        if isinstance(cell.value,str):
            cell.data_type='s'

def main():
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument("folder",type=Path)
    ap.add_argument("--source",help="기준 원본 파일명 (확장자 포함)")
    ap.add_argument("--count",type=int,default=16)
    args=ap.parse_args()
    root=args.folder
    out=root/"02_ITER1_조회대상_추가.xlsx"
    if out.exists(): ap.error(f"이미 존재함 {out}")
    wb=load_workbook(root/"02_ITER1_조회대상.xlsx")
    first,status,issues=[wb[n] for n in ("01_조회대상","02_테이블대조","03_확인필요")]
    pending={key(*r):i for i,r in enumerate(issues.values,1) if r[3]=="미확정 충돌 / 원본 확인"}
    if not pending or len(pending)!=args.count or sum(int(r[4] or 0) for r in list(status.values)[1:])!=args.count:
        ap.error(f"미확정 {len(pending)}건 / 예상 {args.count}건. 02 파일 집계 확인")
    blocked={key(*r) for r in wb["05_회색충돌제외키"].values}
    def merged(k):
        return ("LIMS" if k[0] in ("LIMS1","LIMS2") else k[0],*k[1:])
    seen={merged(key(*r[1:4])) for r in first.iter_rows(min_row=2,values_only=True)}
    refs=defaultdict(lambda:defaultdict(set))
    with closing(load_workbook(root/"Source_검토원본.xlsx",read_only=True,data_only=True)) as review:
        for sheet,line,s,t,c,why,color,file,tab,row in review["01_검토목록"].iter_rows(min_row=2,values_only=True):
            k=key(s,t,c)
            if k not in pending: continue
            if k in blocked or "회색" in text(color).replace("회색 없음","") or "색상 충돌" in text(why):
                ap.error(f"회색 제외 대상 확인 {k}")
            if "작성값 충돌" in text(why):
                refs[file][k].add((sheet,int(line),int(row)))
        for file,keys in sorted(refs.items()): print(file,len(keys),"/",len(pending))
        choices=[f for f,keys in refs.items() if len(keys)==len(pending) and
                 (not args.source or args.source.casefold()==f.casefold())]
        if not choices: ap.error("전부 포함한 기준 파일이 없어 중단. 다른 파일로 보완하지 않음")
        file=sorted(choices,key=str.casefold)[0]
        print("단일 기준 파일",file)
        selected=defaultdict(dict)
        for k,options in refs[file].items():
            sheet,line,row=min(options,key=lambda x:x[2])
            selected[sheet][line]=(k,row)
        data={}
        for sheet,lines in selected.items():
            cols=None
            for i,values in enumerate(review[sheet].iter_rows(max_row=max(lines),values_only=True),1):
                if i<min(lines):
                    h=[norm(x) for x in values]
                    if h[-4:]==["원본행","검토사유","원본파일","원본시트"]: cols=h
                    continue
                if i not in lines: continue
                k,row=lines[i]
                if not cols: ap.error("검토원본 헤더 확인 필요")
                def get(*names):
                    return next((text(values[j]) for j,v in enumerate(cols) if v in names and j<len(values)),"")
                col=get("column","columnname","컬럼","컬럼명","칼럼","칼럼명")
                if col.casefold()!=k[2] or values[len(cols)-4]!=row or values[len(cols)-2]!=file:
                    ap.error(f"원본 대조 실패 {k}")
                data[k]=(row,col,get("column설명","컬럼설명","columndescription","속성명(한글)"),
                         get("datatype","데이터타입","테이터타입"),get("maxlength","length"))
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
    with out.open("xb") as fp: wb.save(fp)
    print(f"추가 {len(pending)}건 / 최종 {first.max_row-1}건",out)

if __name__=="__main__":
    main()
