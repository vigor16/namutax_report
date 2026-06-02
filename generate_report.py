"""
월별 재무 보고서 생성기 v10
- 원본데이터 숨김 시트에 6개 파일 원본 적재
- 보고서 시트 전체 셀 참조 함수
- 기말재고 안분 함수, 매출원가/이익 연동 함수
- 차트 축제목 Windows Excel 호환 (XML 후처리)
"""
import re, os, shutil, zipfile, sys
sys.path.insert(0, '/home/claude')
from chart_builder import replace_charts_in_xlsx, build_chart_xml
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D

def cm(v): return int(v * 360000)
C = {
    "navy":"1B2A4A","blue":"2563EB","lblue":"DBEAFE",
    "green":"059669","lgreen":"D1FAE5","red":"DC2626","lred":"FEE2E2",
    "orange":"D97706","lorange":"FEF3C7","lorange2":"FFF7ED",
    "gray1":"F8FAFC","gray3":"94A3B8","gray4":"475569",
    "white":"FFFFFF","black":"0F172A","a_blue":"3B82F6","b_purple":"7C3AED",
}
def fill(h): return PatternFill("solid", fgColor=h)
def fnt(bold=False,size=9,color="0F172A",name="맑은 고딕"):
    return Font(bold=bold,size=size,color=color,name=name)
def aln(h="center",v="center",wrap=False):
    return Alignment(horizontal=h,vertical=v,wrap_text=wrap)
def bdr():
    s=Side(style="thin",color="CBD5E1")
    return Border(left=s,right=s,top=s,bottom=s)
def wc(ws,row,col,val,bold=False,sz=9,color="0F172A",
       bg=None,ha="center",va="center",nb=False,nfmt=None):
    c=ws.cell(row=row,column=col,value=val)
    c.font=fnt(bold=bold,size=sz,color=color)
    c.alignment=aln(ha,va)
    if bg: c.fill=fill(bg)
    if not nb: c.border=bdr()
    if nfmt: c.number_format=nfmt
    return c
def hr(ws,row,cvs,bg="1B2A4A",fc="FFFFFF",sz=9):
    for col,val in cvs: wc(ws,row,col,val,bold=True,sz=sz,color=fc,bg=bg)
def mt(ws,row,c1,c2,text,bg="1B2A4A",fc="FFFFFF",sz=9):
    ws.merge_cells(start_row=row,start_column=c1,end_row=row,end_column=c2)
    c=ws.cell(row=row,column=c1,value=text)
    c.font=fnt(bold=True,size=sz,color=fc)
    c.fill=fill(bg); c.alignment=aln("left","center")
def set_page(ws,n):
    ws.page_setup.paperSize=ws.PAPERSIZE_A4
    ws.page_setup.orientation="portrait" if n<=6 else "landscape"
    ws.page_setup.fitToPage=True; ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=1
    from openpyxl.worksheet.page import PageMargins
    ws.page_margins=PageMargins(left=0.35,right=0.35,top=0.45,bottom=0.45,header=0.2,footer=0.2)
    ws.print_options.horizontalCentered=True
    ws.oddFooter.right.text="페이지 &P / &N"; ws.oddFooter.right.size=8
def place_chart(ws,chart,col,row,w,h):
    chart.width=w; chart.height=h
    m=AnchorMarker(col=col-1,colOff=cm(0.05),row=row-1,rowOff=cm(0.05))
    a=OneCellAnchor(_from=m,ext=XDRPositiveSize2D(cx=cm(w),cy=cm(h)))
    ws.add_chart(chart,None); ws._charts[-1].anchor=a
def col_layout(n):
    if n<=4:   return 17,11,9.0,7.5,n+2
    elif n<=6: return 15,9,8.5,7.0,n+2
    elif n<=9: return 13,7,9.5,7.0,n+2
    else:      return 12,6,10.5,7.0,n+2

# 차트 데이터 시트
_cws=None; _crow=1
def init_chart_sheet(wb):
    global _cws,_crow
    _cws=wb.create_sheet("_ChartData"); _cws.sheet_state="hidden"; _crow=1
def write_cdata(label,months,dd):
    global _crow
    sr=_crow; _cws.cell(row=sr,column=1,value=f"[{label}]"); sr+=1
    keys=list(dd.keys())
    _cws.cell(row=sr,column=1,value="월")
    for i,k in enumerate(keys): _cws.cell(row=sr,column=2+i,value=k)
    for ri,m in enumerate(months):
        r=sr+1+ri; _cws.cell(row=r,column=1,value=f"{m}월")
        for i,k in enumerate(keys): _cws.cell(row=r,column=2+i,value=dd[k].get(m,0))
    ds=sr; de=sr+len(months); _crow=de+2
    return ds,de
def make_bar(title):
    b=BarChart(); b.type="col"; b.grouping="clustered"; b.style=2
    b.title=title; b.y_axis.numFmt='#,##0'
    b.y_axis.title="금액 (원)"; b.x_axis.title="결산월"
    b.legend.position="b"; b.gapWidth=80; return b
def make_line(title):
    l=LineChart(); l.style=2; l.title=title
    l.y_axis.numFmt='#,##0'; l.y_axis.title="금액 (원)"
    l.x_axis.title="결산월"; l.legend.position="b"; return l

def add_bs(chart,ds,de,ci,clr):
    ref=Reference(_cws,min_col=ci,min_row=ds,max_row=de)
    chart.add_data(ref,titles_from_data=True)
    chart.series[-1].graphicalProperties.solidFill=clr
def add_ls(chart,ds,de,ci,clr):
    ref=Reference(_cws,min_col=ci,min_row=ds,max_row=de)
    chart.add_data(ref,titles_from_data=True)
    s=chart.series[-1]
    s.graphicalProperties.line.solidFill=clr; s.graphicalProperties.line.width=20000
    s.marker.symbol="circle"; s.marker.size=5
    s.marker.graphicalProperties.solidFill=clr; s.marker.graphicalProperties.line.solidFill=clr
def set_cats(chart,ds,de):
    chart.set_categories(Reference(_cws,min_col=1,min_row=ds+1,max_row=de))


# ─────────────────────────────────────────────
# 원본 데이터 파싱 & 원본데이터 시트 적재
# ─────────────────────────────────────────────
def load_raw(filepath):
    df=pd.read_excel(filepath,header=0)
    df.columns=[str(c).strip() for c in df.columns]
    return df

def get_month_cols(df):
    month_cols=[]
    for col in df.columns[1:]:
        m=re.search(r'(\d{4})년(\d{2})월',str(col))
        if m: month_cols.append((col,int(m.group(2))))
    return month_cols

def write_raw_sheet(wb, sheets_data):
    """
    원본데이터 시트에 각 파일 데이터를 블록으로 적재
    반환: {블록명: (시작행, 컬럼맵, 월컬럼리스트)}
    """
    ws=wb.create_sheet("원본데이터"); ws.sheet_state="hidden"
    row=1; block_info={}

    for block_name, df in sheets_data.items():
        ws.cell(row=row,column=1,value=f"[{block_name}]")
        row+=1
        header_row=row
        # 헤더 기록
        for ci,col in enumerate(df.columns):
            ws.cell(row=row,column=1+ci,value=col)
        row+=1
        # 데이터 기록
        data_start=row
        col_map={}  # 과목명 → 행번호
        month_cols=get_month_cols(df)
        lc=df.columns[0]
        for _,r in df.iterrows():
            lbl=str(r.iloc[0]).strip()
            ws.cell(row=row,column=1,value=lbl)
            col_map[lbl]=row
            for ci,col in enumerate(df.columns[1:],2):
                v=r.iloc[ci-1]
                try:
                    fv=float(str(v).replace(',','').replace(' ',''))
                    ws.cell(row=row,column=ci,value=fv)
                except:
                    ws.cell(row=row,column=ci,value=v if pd.notna(v) else None)
            row+=1
        block_info[block_name]={
            'col_map':col_map,
            'month_cols':month_cols,
            'header_row':header_row,
            'data_start':data_start,
            'ws_name':'원본데이터',
        }
        row+=2  # 블록 간 여백
    return ws, block_info

def raw_ref(ws_name, row, col_idx):
    """원본데이터 시트 셀 참조 문자열 반환 (컬럼 인덱스 기반)"""
    return f"'원본데이터'!{get_column_letter(col_idx)}{row}"

def get_col_idx(block, month):
    """월 → 컬럼 인덱스 (원본데이터 시트 기준, 컬럼1=과목, 컬럼2=합계, 컬럼3=1월...)"""
    for i,(col,mn) in enumerate(block['month_cols']):
        if mn==month: return i+3  # 1:과목, 2:합계, 3~:월별
    return None

def get_sum_col_idx():
    return 2  # 합계열은 항상 2번째


# ─────────────────────────────────────────────
# 보고서 시트 작성 (함수 기반)
# ─────────────────────────────────────────────
def write_report_sheet(ws, pl_block, bs_block, name, accent,
                       rm, ry, df_pl_raw, df_bs_raw, is_b_company=False):
    """
    pl_block: 기간별손익 블록 정보
    bs_block: 재무상태표 블록 정보
    is_b_company: B업체(기초재고 있음, 기말안분)
    other_pl: 합산시 다른 회사 블록 (요약대시보드용)
    """
    ws.sheet_view.showGridLines=False
    month_cols=pl_block['month_cols']
    months=[mn for _,mn in month_cols if mn<=rm]
    active_months=[m for m in months]
    n=len(active_months)
    set_page(ws,n)
    lw,dw,cw,ch,ro=col_layout(n); lc=2+n+1

    ws.column_dimensions['A'].width=1.0
    ws.column_dimensions['B'].width=lw
    for i in range(n): ws.column_dimensions[get_column_letter(3+i)].width=dw
    ws.column_dimensions[get_column_letter(lc)].width=dw+1

    # ── 타이틀
    ws.row_dimensions[1].height=3; ws.row_dimensions[2].height=26
    ws.merge_cells(start_row=2,start_column=2,end_row=2,end_column=lc)
    c=ws.cell(row=2,column=2,value=f"{name}  손익계산서  ｜  {ry}년 {rm}월 결산")
    c.font=Font(bold=True,size=13,color="FFFFFF",name="맑은 고딕")
    c.fill=fill(accent); c.alignment=aln("left","center"); c.border=bdr()
    ws.row_dimensions[3].height=3

    # ── 헤더
    hr(ws,4,[(2,"항목")]+[(3+i,f"{m}월") for i,m in enumerate(active_months)]+[(lc,"누계")],bg=accent)
    ws.row_dimensions[4].height=15

    cm_pl=pl_block['col_map']
    sn='원본데이터'

    # ── 헬퍼: 원본 셀 참조 수식
    def ref(label, month=None, use_sum=False):
        """label 행의 month열 참조 수식"""
        r=cm_pl.get(label)
        if r is None: return 0
        if use_sum:
            ci=get_sum_col_idx()
        elif month is not None:
            ci=get_col_idx(pl_block,month)
            if ci is None: return 0
        else:
            ci=get_sum_col_idx()
        return f"='{sn}'!{get_column_letter(ci)}{r}"

    # 기말재고 총액 참조 (원본 합계열)
    end_label=None
    for k in cm_pl.keys():
        if '기말' in k and '기초' not in k: end_label=k; break

    beg_label=None
    for k in cm_pl.keys():
        if '기초' in k: beg_label=k; break

    pur_label=None
    for k in cm_pl.keys():
        if '매입액' in k and '기초' not in k and '기말' not in k: pur_label=k; break

    rev_label='Ⅰ. 매출액'
    sga_label='Ⅳ. 판매비와 관리비'

    # 기말재고 총액 셀주소 (원본 합계열)
    end_row=cm_pl.get(end_label,0)
    end_total_addr=f"'{sn}'!{get_column_letter(get_sum_col_idx())}{end_row}" if end_row else "0"
    # 연초 기초재고 (1월 기초행 합계열)
    beg_row=cm_pl.get(beg_label,0)
    beg_init_addr=f"'{sn}'!{get_column_letter(get_col_idx(pl_block,active_months[0]) if active_months else 2)}{beg_row}" if beg_row else "0"

    # ── 행 번호 추적
    row_map={}  # key → 엑셀 행번호 (함수 참조용)

    def write_row(ws_row, label, formula_cols, bg, bold, sz=9, is_sub=False):
        """formula_cols: {col_idx: formula_or_value}"""
        h=13 if is_sub else 15
        ws.row_dimensions[ws_row].height=h
        wc(ws,ws_row,2,label,bold=bold,bg=bg,ha="left",sz=sz)
        for ci in range(n):
            col=3+ci
            v=formula_cols.get(col,0)
            cell=ws.cell(row=ws_row,column=col,value=v)
            cell.font=fnt(bold=bold,size=sz)
            cell.alignment=aln("right","center")
            cell.fill=fill(bg); cell.border=bdr()
            if isinstance(v,str) and v.startswith('='):
                cell.number_format='#,##0'
            elif isinstance(v,(int,float)):
                cell.number_format='#,##0'
        # 누계열
        sum_col=lc
        sum_v=formula_cols.get(sum_col,0)
        cell=ws.cell(row=ws_row,column=sum_col,value=sum_v)
        cell.font=fnt(bold=True,size=sz)
        cell.alignment=aln("right","center")
        cell.fill=fill(bg); cell.border=bdr()
        if isinstance(sum_v,str) and sum_v.startswith('='):
            cell.number_format='#,##0'
        return ws_row

    cur_row=5

    # ── Ⅰ. 매출액
    rev_formulas={}
    for i,m in enumerate(active_months):
        rev_formulas[3+i]=ref(rev_label,m)
    rev_formulas[lc]=f"=SUM({get_column_letter(3)}{cur_row}:{get_column_letter(2+n)}{cur_row})"
    write_row(cur_row,"Ⅰ. 매출액",rev_formulas,C["gray1"],True)
    rev_row=cur_row; row_map['매출액']=cur_row; cur_row+=1

    # ── 기초재고
    beg_formulas={}
    if is_b_company and beg_label:
        for i,m in enumerate(active_months):
            if i==0:
                # 1월: 원본 기초행 1월열
                beg_formulas[3+i]=ref(beg_label,m)
            else:
                # 2월~: 전월 기말재고 (안분값)
                prev_end_col=get_column_letter(3+i-1)
                beg_formulas[3+i]=f"={prev_end_col}{cur_row+1}"  # 기말행 참조 (아래서 채움)
        # 누계: 연초 기초만
        beg_formulas[lc]=f"={beg_init_addr}"
    elif beg_label:
        for i,m in enumerate(active_months):
            beg_formulas[3+i]=0
        beg_formulas[lc]=0
    write_row(cur_row,"  기초재고",beg_formulas,C["lorange2"],False,8.5,True)
    beg_report_row=cur_row; row_map['기초재고']=cur_row; cur_row+=1

    # ── 당기매입액
    pur_formulas={}
    if pur_label:
        for i,m in enumerate(active_months):
            pur_formulas[3+i]=ref(pur_label,m)
        pur_formulas[lc]=f"=SUM({get_column_letter(3)}{cur_row}:{get_column_letter(2+n)}{cur_row})"
    else:
        for i in range(n): pur_formulas[3+i]=0
        pur_formulas[lc]=0
    write_row(cur_row,"  당기매입액",pur_formulas,C["lorange2"],False,8.5,True)
    pur_report_row=cur_row; row_map['당기매입액']=cur_row; cur_row+=1

    # ── 기말재고 (안분)
    end_formulas={}
    if end_label and end_row:
        for i,m in enumerate(active_months):
            # 기말재고 = 원본 합계열 기말 / 활성월수
            end_formulas[3+i]=f"={end_total_addr}/{n}"
        # 누계: 원본 합계열 기말 그대로
        end_formulas[lc]=f"={end_total_addr}"
    else:
        for i in range(n): end_formulas[3+i]=0
        end_formulas[lc]=0
    write_row(cur_row,"  기말재고(안분)",end_formulas,C["lorange"],False,8.5,True)
    end_report_row=cur_row; row_map['기말재고']=cur_row; cur_row+=1

    # ── 기초재고의 2~n월 참조 수정 (기말행이 확정된 후)
    if is_b_company and beg_label:
        for i in range(1,n):
            prev_end_cell=f"{get_column_letter(3+i-1)}{end_report_row}"
            c=ws.cell(row=beg_report_row,column=3+i)
            c.value=f"={prev_end_cell}"
            c.number_format='#,##0'

    # ── Ⅱ. 매출원가 = 기초 + 매입 - 기말
    cogs_formulas={}
    for i in range(n):
        col=3+i
        bc=f"{get_column_letter(col)}{beg_report_row}"
        pc=f"{get_column_letter(col)}{pur_report_row}"
        ec=f"{get_column_letter(col)}{end_report_row}"
        cogs_formulas[col]=f"={bc}+{pc}-{ec}"
    # 누계: 기초(연초) + 총매입 - 기말총액
    beg_sum=f"{get_column_letter(lc)}{beg_report_row}"
    pur_sum=f"{get_column_letter(lc)}{pur_report_row}"
    end_sum=f"{get_column_letter(lc)}{end_report_row}"
    cogs_formulas[lc]=f"={beg_sum}+{pur_sum}-{end_sum}"
    write_row(cur_row,"Ⅱ. 매출원가",cogs_formulas,C["white"],False)
    cogs_row=cur_row; row_map['매출원가']=cur_row; cur_row+=1

    # ── Ⅲ. 매출총이익 = 매출 - 원가
    gross_formulas={}
    for i in range(n):
        col=3+i
        gross_formulas[col]=f"={get_column_letter(col)}{rev_row}-{get_column_letter(col)}{cogs_row}"
    gross_formulas[lc]=f"={get_column_letter(lc)}{rev_row}-{get_column_letter(lc)}{cogs_row}"
    write_row(cur_row,"Ⅲ. 매출총이익",gross_formulas,C["lblue"],True)
    gross_row=cur_row; row_map['매출총이익']=cur_row; cur_row+=1

    # ── Ⅳ. 판매관리비 (원본 그대로)
    sga_formulas={}
    for i,m in enumerate(active_months):
        sga_formulas[3+i]=ref(sga_label,m)
    sga_formulas[lc]=f"=SUM({get_column_letter(3)}{cur_row}:{get_column_letter(2+n)}{cur_row})"
    write_row(cur_row,"Ⅳ. 판매관리비",sga_formulas,C["white"],False)
    sga_row=cur_row; row_map['판관비']=cur_row; cur_row+=1

    # ── Ⅴ. 영업이익 = 총이익 - 판관비
    op_formulas={}
    for i in range(n):
        col=3+i
        op_formulas[col]=f"={get_column_letter(col)}{gross_row}-{get_column_letter(col)}{sga_row}"
    op_formulas[lc]=f"={get_column_letter(lc)}{gross_row}-{get_column_letter(lc)}{sga_row}"
    write_row(cur_row,"Ⅴ. 영업이익",op_formulas,C["lgreen"],True)
    op_row=cur_row; row_map['영업이익']=cur_row; cur_row+=1

    # 영업외수익/비용
    oinc_label=None; oexp_label=None
    for k in cm_pl.keys():
        if '영업외수익' in k and '비용' not in k: oinc_label=k
        if '영업외비용' in k: oexp_label=k
    oinc_row_map={}; oexp_row_map={}
    for i,m in enumerate(active_months):
        oinc_row_map[3+i]=ref(oinc_label,m) if oinc_label else 0
        oexp_row_map[3+i]=ref(oexp_label,m) if oexp_label else 0
    oinc_row_map[lc]=f"=SUM({get_column_letter(3)}{cur_row}:{get_column_letter(2+n)}{cur_row})"
    write_row(cur_row,"  영업외수익",oinc_row_map,C["gray1"],False,8.5,True)
    oinc_r=cur_row; cur_row+=1
    oexp_row_map[lc]=f"=SUM({get_column_letter(3)}{cur_row}:{get_column_letter(2+n)}{cur_row})"
    write_row(cur_row,"  영업외비용",oexp_row_map,C["gray1"],False,8.5,True)
    oexp_r=cur_row; cur_row+=1

    # ── Ⅹ. 당기순이익 = 영업이익 + 영업외수익 - 영업외비용
    ni_formulas={}
    for i in range(n):
        col=3+i
        ni_formulas[col]=(f"={get_column_letter(col)}{op_row}"
                          f"+{get_column_letter(col)}{oinc_r}"
                          f"-{get_column_letter(col)}{oexp_r}")
    ni_formulas[lc]=(f"={get_column_letter(lc)}{op_row}"
                     f"+{get_column_letter(lc)}{oinc_r}"
                     f"-{get_column_letter(lc)}{oexp_r}")
    write_row(cur_row,"Ⅹ. 당기순이익",ni_formulas,C["lgreen"],True)
    ni_row=cur_row; row_map['당기순이익']=cur_row; cur_row+=1

    # ── 이익률
    ws.row_dimensions[cur_row].height=4; cur_row+=1
    mt(ws,cur_row,2,lc,"  이익률",C["gray4"]); ws.row_dimensions[cur_row].height=14; cur_row+=1
    for ri,(lbl,src_row) in enumerate([("매출총이익률",gross_row),("영업이익률",op_row),("순이익률",ni_row)]):
        ws.row_dimensions[cur_row].height=14
        bg=C["gray1"] if ri%2==0 else C["white"]
        wc(ws,cur_row,2,lbl,bg=bg,ha="left",color=C["gray4"])
        for i in range(n):
            col=3+i
            rev_c=f"{get_column_letter(col)}{rev_row}"
            val_c=f"{get_column_letter(col)}{src_row}"
            cell=ws.cell(row=cur_row,column=col,value=f"=IF({rev_c}<>0,{val_c}/{rev_c},0)")
            cell.font=fnt(); cell.alignment=aln("right"); cell.fill=fill(bg)
            cell.border=bdr(); cell.number_format='0.0%'
        rev_lc=f"{get_column_letter(lc)}{rev_row}"
        val_lc=f"{get_column_letter(lc)}{src_row}"
        cell=ws.cell(row=cur_row,column=lc,value=f"=IF({rev_lc}<>0,{val_lc}/{rev_lc},0)")
        cell.font=fnt(bold=True); cell.alignment=aln("right"); cell.fill=fill(bg)
        cell.border=bdr(); cell.number_format='0.0%'
        cur_row+=1

    # ── 판관비 상세
    ws.row_dimensions[cur_row].height=4; cur_row+=1
    mt(ws,cur_row,2,lc,"  판매비와 관리비 상세",C["gray4"])
    ws.row_dimensions[cur_row].height=14; cur_row+=1
    in_sga=False
    lc_df=df_pl_raw
    if lc_df is not None:
        for _,r in lc_df.iterrows():
            lbl2=str(r.iloc[0]).strip()
            if re.match(r'Ⅳ',lbl2) and '판매비' in lbl2: in_sga=True; continue
            if in_sga and re.match(r'Ⅴ',lbl2): break
            if in_sga and lbl2 and lbl2!='nan' and lbl2 in cm_pl:
                ws.row_dimensions[cur_row].height=13
                bg=C["gray1"] if cur_row%2==0 else C["white"]
                wc(ws,cur_row,2,f"  {lbl2}",bg=bg,ha="left",sz=8.5)
                for i,m in enumerate(active_months):
                    col=3+i
                    cell=ws.cell(row=cur_row,column=col,value=ref(lbl2,m))
                    cell.font=fnt(size=8.5); cell.alignment=aln("right")
                    cell.fill=fill(bg); cell.border=bdr(); cell.number_format='#,##0'
                sum_f=f"=SUM({get_column_letter(3)}{cur_row}:{get_column_letter(2+n)}{cur_row})"
                cell=ws.cell(row=cur_row,column=lc,value=sum_f)
                cell.font=fnt(bold=True,size=8.5); cell.alignment=aln("right")
                cell.fill=fill(bg); cell.border=bdr(); cell.number_format='#,##0'
                cur_row+=1

    # ── 재무상태표 요약
    ws.row_dimensions[cur_row].height=4; cur_row+=1
    mt(ws,cur_row,2,lc,"  재무상태표 요약",accent)
    ws.row_dimensions[cur_row].height=14; cur_row+=1

    # BS 파싱
    bs_cm=bs_block['col_map']
    bs_sn='원본데이터'
    def bs_ref(label):
        r=bs_cm.get(label)
        if r is None:
            for k,v in bs_cm.items():
                if label in k: r=v; break
        if r is None: return 0
        # BS는 두번째 컬럼(당기)
        return f"='{bs_sn}'!{get_column_letter(3)}{r}"

    # 유동부채 참조 (유동비율 계산용)
    cur_asset_ref=None; cur_liab_ref=None
    debt_ref_cell=None; equity_ref_cell=None

    bs_items=[
        ("자산총계","자산총계"),("유동자산","유동자산"),("재고자산","재고자산"),
        ("부채총계","부채총계"),("유동부채","유동부채"),("자본총계","자본총계"),
        ("부채비율",None),("유동비율",None),
    ]
    debt_row_track=None; equity_row_track=None
    cur_asset_row=None; cur_liab_row=None

    for ri,(lbl,key) in enumerate(bs_items):
        ws.row_dimensions[cur_row].height=14
        bg=C["gray1"] if ri%2==0 else C["white"]
        if lc-1>=3: ws.merge_cells(start_row=cur_row,start_column=3,end_row=cur_row,end_column=lc-1)
        wc(ws,cur_row,2,lbl,bg=bg,ha="left",sz=8.5)
        if lbl=="부채비율":
            if debt_row_track and equity_row_track:
                col_bs=get_column_letter(3)
                dr=f"{col_bs}{debt_row_track}"
                er=f"{col_bs}{equity_row_track}"
                f_str=f"=IF({er}<>0,{dr}/{er}*100,0)"
                cell=ws.cell(row=cur_row,column=3,value=f_str)
                cell.font=fnt(bold=True,size=8.5); cell.alignment=aln("right")
                cell.fill=fill(bg); cell.border=bdr(); cell.number_format='0.0"%"'
            else:
                wc(ws,cur_row,3,"N/A",bg=bg,ha="right",sz=8.5)
        elif lbl=="유동비율":
            if cur_asset_row and cur_liab_row:
                col_bs=get_column_letter(3)
                ca=f"{col_bs}{cur_asset_row}"
                cl=f"{col_bs}{cur_liab_row}"
                f_str=f"=IF({cl}<>0,{ca}/{cl}*100,0)"
                cell=ws.cell(row=cur_row,column=3,value=f_str)
                cell.font=fnt(bold=True,size=8.5); cell.alignment=aln("right")
                cell.fill=fill(bg); cell.border=bdr(); cell.number_format='0.0"%"'
            else:
                wc(ws,cur_row,3,"N/A",bg=bg,ha="right",sz=8.5)
        else:
            v=bs_ref(key)
            cell=ws.cell(row=cur_row,column=3,value=v)
            cell.font=fnt(size=8.5); cell.alignment=aln("right")
            cell.fill=fill(bg); cell.border=bdr(); cell.number_format='#,##0'
            if key=="부채총계": debt_row_track=cur_row
            if key=="자본총계": equity_row_track=cur_row
            if key=="유동자산": cur_asset_row=cur_row
            if key=="유동부채": cur_liab_row=cur_row
        cur_row+=1

    # 차트 영역
    ws.row_dimensions[cur_row].height=5; cs=cur_row+1

    # 차트 데이터 (계산값 직접)
    op_vals={}; ni_vals={}; gross_vals={}; rev_vals={}; cogs_vals={}; sga_vals={}
    # 원본에서 값 읽어 계산
    df_pl=df_pl_raw

    def get_val(df, label, month):
        mc=get_month_cols(df)
        col=next((c for c,mn in mc if mn==month),None)
        if col is None: return 0
        for _,row in df.iterrows():
            if str(row.iloc[0]).strip()==label:
                try: return float(row[col]) if pd.notna(row[col]) else 0
                except: return 0
        return 0

    if df_pl is not None:
        beg_init_val=0; end_total_val=0
        if beg_label:
            mc=get_month_cols(df_pl)
            col1=next((c for c,mn in mc if mn==active_months[0]),None) if active_months else None
            if col1:
                for _,rr in df_pl.iterrows():
                    if str(rr.iloc[0]).strip()==beg_label:
                        try: beg_init_val=float(rr[col1]) if pd.notna(rr[col1]) else 0
                        except: beg_init_val=0
        if end_label:
            for _,rr in df_pl.iterrows():
                if str(rr.iloc[0]).strip()==end_label:
                    try: end_total_val=float(rr.iloc[1]) if pd.notna(rr.iloc[1]) else 0
                    except: end_total_val=0
        end_per=end_total_val/n if n else 0

        prev_end=beg_init_val
        for m in active_months:
            pur_v=get_val(df_pl,pur_label,m) if pur_label else 0
            end_v=end_per
            cogs_v=prev_end+pur_v-end_v
            rev_v=get_val(df_pl,rev_label,m)
            sga_v=get_val(df_pl,sga_label,m)
            gross_v=rev_v-cogs_v
            op_v=gross_v-sga_v
            oinc_v=get_val(df_pl,oinc_label,m) if oinc_label else 0
            oexp_v=get_val(df_pl,oexp_label,m) if oexp_label else 0
            ni_v=op_v+oinc_v-oexp_v
            op_vals[m]=op_v; ni_vals[m]=ni_v; gross_vals[m]=gross_v
            rev_vals[m]=rev_v; cogs_vals[m]=cogs_v; sga_vals[m]=sga_v
            prev_end=end_v

    ds1,de1=write_cdata(f"{name}_매출비용",active_months,{
        "매출액":rev_vals,"매출원가":cogs_vals,"판관비":sga_vals})
    ds2,de2=write_cdata(f"{name}_이익",active_months,{
        "매출총이익":gross_vals,"당기순이익":ni_vals})

    bar=make_bar(f"{name} 월별 매출 vs 비용")
    add_bs(bar,ds1,de1,2,C["a_blue"]); add_bs(bar,ds1,de1,3,C["orange"]); add_bs(bar,ds1,de1,4,C["red"])
    set_cats(bar,ds1,de1); place_chart(ws,bar,2,cs,cw,ch)

    line=make_line(f"{name} 이익 추이 (매출총이익/순이익)")
    add_ls(line,ds2,de2,2,C["lblue"]); add_ls(line,ds2,de2,3,C["a_blue"])
    set_cats(line,ds2,de2); place_chart(ws,line,2+ro,cs,cw,ch)

    return {
        'row_map':row_map,'rev_row':rev_row,'cogs_row':cogs_row,
        'gross_row':gross_row,'op_row':op_row,'ni_row':ni_row,
        'sga_row':sga_row,'active_months':active_months,'lc':lc,
        'op_vals':op_vals,'ni_vals':ni_vals,'gross_vals':gross_vals,
        'rev_vals':rev_vals,'cogs_vals':cogs_vals,'sga_vals':sga_vals,
    }


# ─────────────────────────────────────────────
# 요약 대시보드
# ─────────────────────────────────────────────
def write_dashboard(ws, a_info, b_info, a_bs, b_bs, rm, ry):
    ws.sheet_view.showGridLines=False
    months=a_info['active_months']; n=len(months)
    set_page(ws,n)
    lw,dw,cw,ch,ro=col_layout(n); lc=2+n+1

    ws.column_dimensions['A'].width=1.0; ws.column_dimensions['B'].width=lw
    for i in range(n): ws.column_dimensions[get_column_letter(3+i)].width=dw
    ws.column_dimensions[get_column_letter(lc)].width=dw+1

    ws.row_dimensions[1].height=3; ws.row_dimensions[2].height=26
    ws.merge_cells(start_row=2,start_column=2,end_row=2,end_column=lc)
    c=ws.cell(row=2,column=2,
        value=f"통합 재무 보고서  ｜  {ry}년 {rm}월 결산  ｜  A. 푸디코리아  +  B. 푸디홀딩스")
    c.font=Font(bold=True,size=13,color="FFFFFF",name="맑은 고딕")
    c.fill=fill(C["navy"]); c.alignment=aln("left","center"); c.border=bdr()
    ws.row_dimensions[3].height=3

    # KPI: 시트 누계열 직접 참조 (A/B 각 시트의 G열 누계)
    # 시트가 아직 작성 전이므로 row_map에서 행번호 참조
    a_sn_ref="② A_푸디코리아 손익"; b_sn_ref="③ B_푸디홀딩스 손익"
    lc_ref = 2+len(months)+1  # 누계열 컬럼 번호

    def sheet_sum(sn, row):
        """시트의 누계열(lc_ref) 참조 수식"""
        return f"='{sn}'!{get_column_letter(lc_ref)}{row}" if row else "0"

    # Python 계산값은 차트/서브텍스트용으로만 유지
    def s(d): return sum(d.get(m,0) for m in months)
    a_rev=s(a_info['rev_vals']); b_rev=s(b_info['rev_vals'])
    ab_rev=a_rev+b_rev
    a_op=s(a_info['op_vals']); b_op=s(b_info['op_vals'])
    ab_op=a_op+b_op
    a_ni=s(a_info['ni_vals']); b_ni=s(b_info['ni_vals'])
    ab_ni=a_ni+b_ni
    a_sg=s(a_info['sga_vals']); b_sg=s(b_info['sga_vals'])
    ab_sg=a_sg+b_sg

    # 누계 참조용 (시트 G열)
    ar_rev=a_info['rev_row']; br_rev=b_info['rev_row']
    ar_op=a_info['op_row'];   br_op=b_info['op_row']
    ar_ni=a_info['ni_row'];   br_ni=b_info['ni_row']
    ar_sg=a_info['sga_row'];  br_sg=b_info['sga_row']

    half=max(1,(lc-1)//2); le=1+half; rs=le+1; re=lc
    def kpi(sr,sc,ec,title,val,sub,accent,light):
        for dr,txt,fsz in [(0,title,8),(1,val,14),(2,sub,7.5)]:
            ws.row_dimensions[sr+dr].height=[12,20,11][dr]
            ws.merge_cells(start_row=sr+dr,start_column=sc,end_row=sr+dr,end_column=ec)
            c=ws.cell(row=sr+dr,column=sc,value=txt)
            c.fill=fill(light); c.alignment=aln("left","center"); c.border=bdr()
            if dr==1:
                c.font=Font(bold=True,size=fsz,color=C["black"],name="맑은 고딕")
                c.number_format='#,##0'
            elif dr==0: c.font=Font(bold=True,size=fsz,color=accent,name="맑은 고딕")
            else: c.font=Font(size=fsz,color=C["gray3"],name="맑은 고딕")

    op_m=ab_op/ab_rev*100 if ab_rev else 0; ni_m=ab_ni/ab_rev*100 if ab_rev else 0

    # KPI 카드 작성 함수 (수식 버전)
    def kpi_formula(sr, sc, ec, title, formula_val, sub, accent, light):
        """수식이 들어가는 KPI 카드"""
        for dr, txt, fsz in [(0,title,8),(1,formula_val,14),(2,sub,7.5)]:
            ws.row_dimensions[sr+dr].height=[12,20,11][dr]
            ws.merge_cells(start_row=sr+dr,start_column=sc,end_row=sr+dr,end_column=ec)
            c=ws.cell(row=sr+dr,column=sc,value=txt)
            c.fill=fill(light); c.alignment=aln("left","center"); c.border=bdr()
            if dr==1:
                if isinstance(txt, str) and txt.startswith('='):
                    c.value=txt
                    c.number_format='#,##0'
                else:
                    c.number_format='#,##0'
                c.font=Font(bold=True,size=fsz,color=C["black"],name="맑은 고딕")
            elif dr==0:
                c.font=Font(bold=True,size=fsz,color=accent,name="맑은 고딕")
            else:
                c.font=Font(size=fsz,color=C["gray3"],name="맑은 고딕")

    # 합산 수식: A시트누계 + B시트누계
    lcc=get_column_letter(lc_ref)
    f_rev=f"='{a_sn_ref}'!{lcc}{ar_rev}+'{b_sn_ref}'!{lcc}{br_rev}"
    f_op =f"='{a_sn_ref}'!{lcc}{ar_op}+'{b_sn_ref}'!{lcc}{br_op}"
    f_ni =f"='{a_sn_ref}'!{lcc}{ar_ni}+'{b_sn_ref}'!{lcc}{br_ni}"
    f_sg =f"='{a_sn_ref}'!{lcc}{ar_sg}+'{b_sn_ref}'!{lcc}{br_sg}"

    kpi(4,2,le,"▸ 합산 매출액 (누계)",ab_rev,f"A: {a_rev:,.0f}  |  B: {b_rev:,.0f}",C["blue"],C["lblue"])
    kpi(4,rs,re,"▸ 합산 영업이익 (누계)",ab_op,
        f"이익률 {op_m:.1f}%  |  A: {a_op:,.0f}  B: {b_op:,.0f}",
        C["green"] if ab_op>=0 else C["red"],C["lgreen"] if ab_op>=0 else C["lred"])
    kpi(7,2,le,"▸ 합산 당기순이익 (누계)",ab_ni,
        f"순이익률 {ni_m:.1f}%  |  A: {a_ni:,.0f}  B: {b_ni:,.0f}",
        C["green"] if ab_ni>=0 else C["red"],C["lgreen"] if ab_ni>=0 else C["lred"])
    kpi(7,rs,re,"▸ 합산 판매관리비 (누계)",ab_sg,
        f"매출대비 {ab_sg/ab_rev*100:.1f}%  |  A: {a_sg:,.0f}  B: {b_sg:,.0f}",
        C["orange"],C["lorange"])

    # KPI 금액 셀을 수식으로 덮어쓰기 (2번째 행 = sr+1)
    for sr,lc_f,accent_c,light_c in [
        (4, f_rev, C["blue"],  C["lblue"]),
        (4, f_op,  C["green"] if ab_op>=0 else C["red"], C["lgreen"] if ab_op>=0 else C["lred"]),
        (7, f_ni,  C["green"] if ab_ni>=0 else C["red"], C["lgreen"] if ab_ni>=0 else C["lred"]),
        (7, f_sg,  C["orange"], C["lorange"]),
    ]:
        pass  # kpi()가 이미 val을 숫자로 써서, 아래서 덮어씀

    # 각 KPI 금액 셀 수식으로 덮어쓰기
    def overwrite_kpi_val(sr, sc, ec, formula, accent, light):
        val_row = sr+1
        ws.merge_cells(start_row=val_row,start_column=sc,end_row=val_row,end_column=ec)
        c=ws.cell(row=val_row,column=sc,value=formula)
        c.font=Font(bold=True,size=14,color=C["black"],name="맑은 고딕")
        c.number_format='#,##0'
        c.fill=fill(light); c.alignment=aln("left","center"); c.border=bdr()

    overwrite_kpi_val(4, 2, le, f_rev, C["blue"], C["lblue"])
    overwrite_kpi_val(4, rs, re, f_op,
        C["green"] if ab_op>=0 else C["red"],
        C["lgreen"] if ab_op>=0 else C["lred"])
    overwrite_kpi_val(7, 2, le, f_ni,
        C["green"] if ab_ni>=0 else C["red"],
        C["lgreen"] if ab_ni>=0 else C["lred"])
    overwrite_kpi_val(7, rs, re, f_sg, C["orange"], C["lorange"])
    ws.row_dimensions[10].height=3

    # 손익표 (시트 참조)
    mt(ws,11,2,lc,"  월별 합산 손익 요약  (단위: 원)",C["navy"]); ws.row_dimensions[11].height=16
    hr(ws,12,[(2,"항목")]+[(3+i,f"{m}월") for i,m in enumerate(months)]+[(lc,"누계")],bg=C["blue"])
    ws.row_dimensions[12].height=15

    a_sn="② A_푸디코리아 손익"; b_sn="③ B_푸디홀딩스 손익"
    dash_rows=[
        ("Ⅰ. 매출액","rev_row",C["gray1"],True),
        ("  기초재고","row_map.기초재고",C["lorange2"],False),
        ("  당기매입액","row_map.당기매입액",C["lorange2"],False),
        ("  기말재고(안분)","row_map.기말재고",C["lorange"],False),
        ("Ⅱ. 매출원가","cogs_row",C["white"],False),
        ("Ⅲ. 매출총이익","gross_row",C["lblue"],True),
        ("Ⅳ. 판매관리비","sga_row",C["white"],False),
        ("Ⅴ. 영업이익","op_row",C["lgreen"],True),
        ("Ⅹ. 당기순이익","ni_row",C["lgreen"],True),
    ]
    cur_row=13
    for lbl,key_str,bg,bold in dash_rows:
        ws.row_dimensions[cur_row].height=13 if "재고" in lbl or "매입" in lbl else 15
        sz=8.5 if ("재고" in lbl or "매입" in lbl) else 9
        wc(ws,cur_row,2,lbl,bold=bold,bg=bg,ha="left",sz=sz)
        # 키 파싱
        if key_str.startswith("row_map."):
            rk=key_str.split(".")[1]
            a_r=a_info['row_map'].get(rk); b_r=b_info['row_map'].get(rk)
        else:
            a_r=a_info.get(key_str); b_r=b_info.get(key_str)
        for i,m in enumerate(months):
            col=3+i; cl=get_column_letter(col)
            av=f"'{a_sn}'!{cl}{a_r}" if a_r else "0"
            bv=f"'{b_sn}'!{cl}{b_r}" if b_r else "0"
            cell=ws.cell(row=cur_row,column=col,value=f"={av}+{bv}")
            cell.font=fnt(bold=bold,size=sz); cell.alignment=aln("right")
            cell.fill=fill(bg); cell.border=bdr(); cell.number_format='#,##0'
        # 누계
        lcc=get_column_letter(lc)
        av=f"'{a_sn}'!{lcc}{a_r}" if a_r else "0"
        bv=f"'{b_sn}'!{lcc}{b_r}" if b_r else "0"
        cell=ws.cell(row=cur_row,column=lc,value=f"={av}+{bv}")
        cell.font=fnt(bold=True,size=sz); cell.alignment=aln("right")
        cell.fill=fill(bg); cell.border=bdr(); cell.number_format='#,##0'
        cur_row+=1

    # BS 나란히
    ws.row_dimensions[cur_row].height=3; cur_row+=1
    mt(ws,cur_row,2,le,"  재무상태표 - A (푸디코리아)",C["blue"])
    mt(ws,cur_row,rs,re,"  재무상태표 - B (푸디홀딩스)",C["b_purple"])
    ws.row_dimensions[cur_row].height=16; cur_row+=1
    hr(ws,cur_row,[(2,"항목"),(le,"금액(원)")],bg=C["blue"])
    hr(ws,cur_row,[(rs,"항목"),(re,"금액(원)")],bg=C["b_purple"])
    for col in range(3,le): wc(ws,cur_row,col,"",bg=C["blue"],bold=True,color="FFFFFF")
    for col in range(rs+1,re): wc(ws,cur_row,col,"",bg=C["b_purple"],bold=True,color="FFFFFF")
    ws.row_dimensions[cur_row].height=14; cur_row+=1

    a_bs_cm=a_bs['col_map']; b_bs_cm=b_bs['col_map']
    def bs_v(cm,label):
        r=cm.get(label)
        if r is None:
            for k,v in cm.items():
                if label in k: r=v; break
        if r is None: return 0
        return f"='원본데이터'!{get_column_letter(3)}{r}"

    # 부채비율/유동비율 행 추적
    a_debt_r=a_bs_cm.get('부채총계') or next((v for k,v in a_bs_cm.items() if '부채총계' in k),None)
    a_eq_r=a_bs_cm.get('자본총계') or next((v for k,v in a_bs_cm.items() if '자본총계' in k),None)
    a_ca_r=a_bs_cm.get('유동자산') or next((v for k,v in a_bs_cm.items() if '유동자산' in k),None)
    a_cl_r=a_bs_cm.get('유동부채') or next((v for k,v in a_bs_cm.items() if '유동부채' in k),None)
    b_debt_r=b_bs_cm.get('부채총계') or next((v for k,v in b_bs_cm.items() if '부채총계' in k),None)
    b_eq_r=b_bs_cm.get('자본총계') or next((v for k,v in b_bs_cm.items() if '자본총계' in k),None)
    b_ca_r=b_bs_cm.get('유동자산') or next((v for k,v in b_bs_cm.items() if '유동자산' in k),None)
    b_cl_r=b_bs_cm.get('유동부채') or next((v for k,v in b_bs_cm.items() if '유동부채' in k),None)

    bs_dash=[
        ("자산총계","자산총계"),("유동자산","유동자산"),("재고자산","재고자산"),
        ("부채총계","부채총계"),("유동부채","유동부채"),("자본총계","자본총계"),
        ("부채비율",None),("유동비율",None),
    ]
    a_dr_row=None; a_cr_row=None; b_dr_row=None; b_cr_row=None
    debt_tracked_a=None; eq_tracked_a=None; ca_tracked_a=None; cl_tracked_a=None
    debt_tracked_b=None; eq_tracked_b=None; ca_tracked_b=None; cl_tracked_b=None

    for ri,(lbl,key) in enumerate(bs_dash):
        ws.row_dimensions[cur_row].height=14; bg=C["gray1"] if ri%2==0 else C["white"]
        if le-1>=3: ws.merge_cells(start_row=cur_row,start_column=3,end_row=cur_row,end_column=le-1)
        if re-1>=rs+1: ws.merge_cells(start_row=cur_row,start_column=rs+1,end_row=cur_row,end_column=re-1)
        wc(ws,cur_row,2,lbl,bg=bg,ha="left",sz=8.5)
        wc(ws,cur_row,rs,lbl,bg=bg,ha="left",sz=8.5)
        if lbl=="부채비율":
            for sc,dt,eq in [(3,debt_tracked_a,eq_tracked_a),(rs+1,debt_tracked_b,eq_tracked_b)]:
                if dt and eq:
                    cl=get_column_letter(sc)
                    f=f"=IF({cl}{eq}<>0,{cl}{dt}/{cl}{eq}*100,0)"
                    cell=ws.cell(row=cur_row,column=sc,value=f)
                    cell.font=fnt(bold=True,size=8.5); cell.alignment=aln("right")
                    cell.fill=fill(bg); cell.border=bdr(); cell.number_format='0.0"%"'
                else:
                    wc(ws,cur_row,sc,"N/A",bg=bg,ha="right",sz=8.5)
        elif lbl=="유동비율":
            for sc,ca,cl_r in [(3,ca_tracked_a,cl_tracked_a),(rs+1,ca_tracked_b,cl_tracked_b)]:
                if ca and cl_r:
                    cl=get_column_letter(sc)
                    f=f"=IF({cl}{cl_r}<>0,{cl}{ca}/{cl}{cl_r}*100,0)"
                    cell=ws.cell(row=cur_row,column=sc,value=f)
                    cell.font=fnt(bold=True,size=8.5); cell.alignment=aln("right")
                    cell.fill=fill(bg); cell.border=bdr(); cell.number_format='0.0"%"'
                else:
                    wc(ws,cur_row,sc,"N/A",bg=bg,ha="right",sz=8.5)
        else:
            av=bs_v(a_bs_cm,key); bv=bs_v(b_bs_cm,key)
            for sc,val in [(3,av),(rs+1,bv)]:
                cell=ws.cell(row=cur_row,column=sc,value=val)
                cell.font=fnt(size=8.5); cell.alignment=aln("right")
                cell.fill=fill(bg); cell.border=bdr(); cell.number_format='#,##0'
            if key=="부채총계": debt_tracked_a=cur_row; debt_tracked_b=cur_row
            if key=="자본총계": eq_tracked_a=cur_row; eq_tracked_b=cur_row
            if key=="유동자산": ca_tracked_a=cur_row; ca_tracked_b=cur_row
            if key=="유동부채": cl_tracked_a=cur_row; cl_tracked_b=cur_row
        cur_row+=1

    ws.row_dimensions[cur_row].height=5; cs=cur_row+1

    # 차트
    ab_rev_vals={m:a_info['rev_vals'].get(m,0)+b_info['rev_vals'].get(m,0) for m in months}
    ab_cogs_vals={m:a_info['cogs_vals'].get(m,0)+b_info['cogs_vals'].get(m,0) for m in months}
    ab_sga_vals={m:a_info['sga_vals'].get(m,0)+b_info['sga_vals'].get(m,0) for m in months}
    ab_gross_vals={m:a_info['gross_vals'].get(m,0)+b_info['gross_vals'].get(m,0) for m in months}
    ab_op_vals={m:a_info['op_vals'].get(m,0)+b_info['op_vals'].get(m,0) for m in months}
    ab_ni_vals={m:a_info['ni_vals'].get(m,0)+b_info['ni_vals'].get(m,0) for m in months}

    ds1,de1=write_cdata("대시보드_매출비용",months,{
        "매출액":ab_rev_vals,"매출원가":ab_cogs_vals,"판관비":ab_sga_vals})
    ds2,de2=write_cdata("대시보드_이익",months,{
        "매출총이익":ab_gross_vals,"당기순이익":ab_ni_vals})

    bar=make_bar("합산 월별 매출 vs 비용")
    add_bs(bar,ds1,de1,2,C["a_blue"]); add_bs(bar,ds1,de1,3,C["orange"]); add_bs(bar,ds1,de1,4,C["red"])
    set_cats(bar,ds1,de1); place_chart(ws,bar,2,cs,cw,ch)

    line=make_line("이익 추이 (매출총이익 / 당기순이익)")
    add_ls(line,ds2,de2,2,C["lblue"]); add_ls(line,ds2,de2,3,C["a_blue"])
    set_cats(line,ds2,de2); place_chart(ws,line,2+ro,cs,cw,ch)


# ─────────────────────────────────────────────
# 합산 비교 시트
# ─────────────────────────────────────────────
def write_combined(ws, a_info, b_info, rm, ry):
    ws.sheet_view.showGridLines=False
    months=a_info['active_months']; n=len(months)
    set_page(ws,n)
    lw,dw,cw,ch,ro=col_layout(n); lc=2+n+1
    ws.column_dimensions['A'].width=1.0; ws.column_dimensions['B'].width=lw
    for i in range(n): ws.column_dimensions[get_column_letter(3+i)].width=dw
    ws.column_dimensions[get_column_letter(lc)].width=dw+1

    ws.row_dimensions[1].height=3; ws.row_dimensions[2].height=24
    ws.merge_cells(start_row=2,start_column=2,end_row=2,end_column=lc)
    c=ws.cell(row=2,column=2,value=f"A + B 합산 손익 비교  ｜  {ry}년 {rm}월 결산")
    c.font=Font(bold=True,size=13,color="FFFFFF",name="맑은 고딕")
    c.fill=fill(C["navy"]); c.alignment=aln("left","center"); c.border=bdr()
    ws.row_dimensions[3].height=3

    half=max(1,(lc-1)//2); le=1+half; rs=le+1; re=lc
    mt(ws,4,2,le,"  A. 푸디코리아",C["blue"]); mt(ws,4,rs,re,"  B. 푸디홀딩스",C["b_purple"])
    ws.row_dimensions[4].height=15
    hr(ws,5,[(2,"항목"),(le,"누계")],bg=C["blue"])
    hr(ws,5,[(rs,"항목"),(re,"누계")],bg=C["b_purple"])
    for col in range(3,le): wc(ws,5,col,"",bg=C["blue"],bold=True,color="FFFFFF")
    for col in range(rs+1,re): wc(ws,5,col,"",bg=C["b_purple"],bold=True,color="FFFFFF")
    ws.row_dimensions[5].height=14

    a_sn="② A_푸디코리아 손익"; b_sn="③ B_푸디홀딩스 손익"
    cmp_keys=[("매출액","rev_row"),("매출원가","cogs_row"),("매출총이익","gross_row"),
              ("판매관리비","sga_row"),("영업이익","op_row"),("당기순이익","ni_row")]
    row=6
    for ri,(lbl,rk) in enumerate(cmp_keys):
        ws.row_dimensions[row].height=14
        bold="이익" in lbl or lbl=="매출액"
        bg=C["lgreen"] if "이익" in lbl else (C["lblue"] if lbl=="매출액" else C["gray1"])
        ar=a_info.get(rk); br=b_info.get(rk)
        for sc,ec,sh,r_ in [(2,le,a_sn,ar),(rs,re,b_sn,br)]:
            if ec-1>=sc+1: ws.merge_cells(start_row=row,start_column=sc+1,end_row=row,end_column=ec-1)
            wc(ws,row,sc,lbl,bold=bold,bg=bg,ha="left")
            if r_:
                cell=ws.cell(row=row,column=sc+1,value=f"='{sh}'!{get_column_letter(lc)}{r_}")
                cell.font=fnt(bold=bold); cell.alignment=aln("right")
                cell.fill=fill(bg); cell.border=bdr(); cell.number_format='#,##0'
            else:
                wc(ws,row,sc+1,0,bg=bg,ha="right",nfmt='#,##0')
        row+=1

    ws.row_dimensions[row].height=3; row+=1
    mt(ws,row,2,lc,"  A + B 합산 월별 손익  (단위: 원)",C["navy"])
    ws.row_dimensions[row].height=16; row+=1
    hr(ws,row,[(2,"항목")]+[(3+i,f"{m}월") for i,m in enumerate(months)]+[(lc,"누계")],bg=C["navy"])
    ws.row_dimensions[row].height=15; row+=1

    for lbl,rk,bg,bold in [
        ("Ⅰ. 매출액","rev_row",C["gray1"],True),
        ("  기초재고","row_map.기초재고",C["lorange2"],False),
        ("  당기매입액","row_map.당기매입액",C["lorange2"],False),
        ("  기말재고(안분)","row_map.기말재고",C["lorange"],False),
        ("Ⅱ. 매출원가","cogs_row",C["white"],False),
        ("Ⅲ. 매출총이익","gross_row",C["lblue"],True),
        ("Ⅳ. 판매관리비","sga_row",C["white"],False),
        ("Ⅴ. 영업이익","op_row",C["lgreen"],True),
        ("Ⅹ. 당기순이익","ni_row",C["lgreen"],True),
    ]:
        sz=8.5 if ("재고" in lbl or "매입" in lbl) else 9
        ws.row_dimensions[row].height=13 if sz==8.5 else 15
        wc(ws,row,2,lbl,bold=bold,bg=bg,ha="left",sz=sz)
        if rk.startswith("row_map."):
            k=rk.split(".")[1]; ar=a_info['row_map'].get(k); br=b_info['row_map'].get(k)
        else:
            ar=a_info.get(rk); br=b_info.get(rk)
        for i,m in enumerate(months):
            col=3+i; cl=get_column_letter(col)
            av=f"'{a_sn}'!{cl}{ar}" if ar else "0"
            bv=f"'{b_sn}'!{cl}{br}" if br else "0"
            cell=ws.cell(row=row,column=col,value=f"={av}+{bv}")
            cell.font=fnt(bold=bold,size=sz); cell.alignment=aln("right")
            cell.fill=fill(bg); cell.border=bdr(); cell.number_format='#,##0'
        lcc=get_column_letter(lc)
        av=f"'{a_sn}'!{lcc}{ar}" if ar else "0"
        bv=f"'{b_sn}'!{lcc}{br}" if br else "0"
        cell=ws.cell(row=row,column=lc,value=f"={av}+{bv}")
        cell.font=fnt(bold=True,size=sz); cell.alignment=aln("right")
        cell.fill=fill(bg); cell.border=bdr(); cell.number_format='#,##0'
        row+=1

    ws.row_dimensions[row].height=5; cs=row+1
    ab_rev={m:a_info['rev_vals'].get(m,0)+b_info['rev_vals'].get(m,0) for m in months}
    ab_op={m:a_info['op_vals'].get(m,0)+b_info['op_vals'].get(m,0) for m in months}
    ab_ni={m:a_info['ni_vals'].get(m,0)+b_info['ni_vals'].get(m,0) for m in months}
    ab_gross={m:a_info['gross_vals'].get(m,0)+b_info['gross_vals'].get(m,0) for m in months}

    ds1,de1=write_cdata("합산_매출",months,{"A 매출":a_info['rev_vals'],"B 매출":b_info['rev_vals']})
    ds2,de2=write_cdata("합산_이익",months,{
        "A 영업이익":a_info['op_vals'],"B 영업이익":b_info['op_vals']})

    bar=make_bar("A vs B 월별 매출 비교")
    add_bs(bar,ds1,de1,2,C["a_blue"]); add_bs(bar,ds1,de1,3,C["b_purple"])
    set_cats(bar,ds1,de1); place_chart(ws,bar,2,cs,cw,ch)
    line=make_line("A vs B 영업이익 추이")
    add_ls(line,ds2,de2,2,C["a_blue"]); add_ls(line,ds2,de2,3,C["b_purple"])
    set_cats(line,ds2,de2); place_chart(ws,line,2+ro,cs,cw,ch)


# ─────────────────────────────────────────────
# XML 후처리 (차트 축 제목)
# ─────────────────────────────────────────────
# ─────────────────────────────────────────────
# 차트 XML 교체 (xlsxwriter → openpyxl 파일에 이식)
# ─────────────────────────────────────────────
def fix_chart_xml(xlsx_path, chart_series_map):
    """
    chart_series_map: {chart_idx: (chart_type, series_list, title, x_title, y_title)}
    xlsxwriter로 생성한 완벽한 차트 XML로 교체
    """
    import tempfile

    tmp = xlsx_path + '.bak'
    shutil.copy2(xlsx_path, tmp)

    with zipfile.ZipFile(tmp, 'r') as zin:
        names = zin.namelist()
        all_data = {n: zin.read(n) for n in names}

    for chart_idx, (ctype, series_list, title, xt, yt) in chart_series_map.items():
        chart_key = f'xl/charts/chart{chart_idx}.xml'
        if chart_key not in all_data:
            continue

        orig_xml = all_data[chart_key].decode('utf-8')

        # xlsxwriter로 새 차트 XML 생성
        new_xml = build_chart_xml(ctype, series_list, title, xt, yt)

        # 원본의 _ChartData 참조 추출 (순서 보존)
        orig_refs = re.findall(r"'_ChartData'!\\$[A-Z]+\\$\d+:\\$[A-Z]+\\$\d+|'_ChartData'![A-Z]\d+", orig_xml)
        new_refs  = re.findall(r"'_CD'!\\$[A-Z]+\\$\d+:\\$[A-Z]+\\$\d+|'_CD'![A-Z]\d+", new_xml)

        result = new_xml
        for nr, orr in zip(new_refs, orig_refs):
            result = result.replace(nr, orr, 1)
        result = result.replace("'_CD'", "'_ChartData'")

        all_data[chart_key] = result.encode('utf-8')
        print(f"  차트{chart_idx} [{title[:20]}] 교체완료")

    with zipfile.ZipFile(xlsx_path, 'w', zipfile.ZIP_DEFLATED) as zout:
        for name, data in all_data.items():
            zout.writestr(name, data)

    os.remove(tmp)



def generate_report(a_mp,a_pp,a_bp,b_mp,b_pp,b_bp,out=None):
    print("📂 파일 읽는 중...")
    base='/mnt/user-data/uploads'
    a_df=load_raw(a_mp); b_df=load_raw(b_mp)
    a_bs_df=load_raw(a_bp); b_bs_df=load_raw(b_bp)

    # 결산월 파악
    a_mc=get_month_cols(a_df)
    a_months=[mn for _,mn in a_mc]

    # 활성월: 매출 또는 매입이 있는 월
    rm=4; ry=2026  # 4월 결산
    print(f"📅 {ry}년 {rm}월 결산")

    wb=Workbook()

    # 원본데이터 시트
    sheets_data={
        'A_손익':a_df,'B_손익':b_df,
        'A_재무상태표':a_bs_df,'B_재무상태표':b_bs_df,
    }
    raw_ws,block_info=write_raw_sheet(wb,sheets_data)

    # 시트 생성
    ws1=wb.active; ws1.title="① 요약 대시보드"
    ws2=wb.create_sheet("② A_푸디코리아 손익")
    ws3=wb.create_sheet("③ B_푸디홀딩스 손익")
    ws4=wb.create_sheet("④ A+B 합산 비교")
    init_chart_sheet(wb)

    print("✏️  A업체 손익 시트...")
    a_info=write_report_sheet(ws2,block_info['A_손익'],block_info['A_재무상태표'],
                               "A. 푸디코리아",C["blue"],rm,ry,a_df,a_bs_df,is_b_company=False)

    print("✏️  B업체 손익 시트...")
    b_info=write_report_sheet(ws3,block_info['B_손익'],block_info['B_재무상태표'],
                               "B. 푸디홀딩스",C["b_purple"],rm,ry,b_df,b_bs_df,is_b_company=True)

    print("✏️  요약 대시보드...")
    # single_company 모드면 B=A로 처리 (합산=A만)
    write_dashboard(ws1,a_info,b_info,block_info['A_재무상태표'],block_info['B_재무상태표'],rm,ry)

    print("✏️  합산 비교 시트...")
    write_combined(ws4,a_info,b_info,rm,ry)

    if not out: out=f"/mnt/user-data/outputs/재무보고서_{ry}{rm:02d}.xlsx"
    os.makedirs(os.path.dirname(out),exist_ok=True)
    wb.save(out)
    print("🔧 차트 XML 수정 중...")
    fix_chart_xml_simple(out)
    print(f"✅ 완료: {out}")
    return out

def fix_chart_xml_simple(xlsx_path):
    tmp = xlsx_path + '.tmp'
    shutil.copy2(xlsx_path, tmp)
    with zipfile.ZipFile(tmp,'r') as zin:
        names = zin.namelist()
        chart_files = [n for n in names if re.match(r'xl/charts/chart\d+\.xml$', n)]
        new_files = {}
        for cf in chart_files:
            xml = zin.read(cf).decode('utf-8')
            s = xml.find('<catAx>'); e = xml.find('</catAx>') + 8
            if s >= 0 and e > s:
                block = xml[s:e]
                block = re.sub(r'<axPos val="[^"]*"/?>', '<axPos val="b"/>', block)
                xml = xml[:s] + block + xml[e:]
            for ax in ['catAx','valAx']:
                s2 = xml.find(f'<{ax}>'); e2 = xml.find(f'</{ax}>') + len(ax) + 3
                if s2 >= 0 and e2 > s2:
                    block = xml[s2:e2]
                    if '<delete' not in block:
                        block = block.replace('</scaling>', '</scaling><delete val="0"/>', 1)
                    xml = xml[:s2] + block + xml[e2:]
            new_files[cf] = xml.encode('utf-8')
        with zipfile.ZipFile(xlsx_path,'w',zipfile.ZIP_DEFLATED) as zout:
            for name in names:
                zout.writestr(name, new_files[name] if name in new_files else zin.read(name))
    os.remove(tmp)


if __name__=="__main__":
    base="/mnt/user-data/uploads"
    generate_report(
        f"{base}/기간별손익계산서_월별__20260530.xlsx",
        f"{base}/손익계산서_과목별__20260530.xlsx",
        f"{base}/재무상태표_과목별__20260530.xlsx",
        f"{base}/B_기간별손익계산서_월별__20260530.xlsx",
        f"{base}/B_손익계산서_과목별__20260530.xlsx",
        f"{base}/B_재무상태표_과목별__20260530.xlsx",
    )

