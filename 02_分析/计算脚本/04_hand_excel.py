# -*- coding: utf-8 -*-
import json, os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

ROOT=os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
D=json.load(open(os.path.join(ROOT,"02_分析","中间结果","20_metrics.json"),encoding="utf-8"))["hand"]
OUT=os.path.join(ROOT,"05_过程材料","01_手算工作簿.xlsx"); os.makedirs(os.path.dirname(OUT),exist_ok=True)

NAVY="1F3B45"; GREEN="E8F1ED"; LIGHT="F5F8F7"; WARN="FBE9E7"
thin=Side(style="thin",color="BFC9C6"); B=Border(left=thin,right=thin,top=thin,bottom=thin)
wb=Workbook(); ws=wb.active; ws.title="手算明细"

ws.merge_cells("A1:K1")
ws["A1"]="P003 / Amazon-US / 2025-09 逐笔手算底稿"
ws["A1"].font=Font(name="微软雅黑",size=15,bold=True,color="FFFFFF"); ws["A1"].fill=PatternFill("solid",fgColor=NAVY)
ws["A1"].alignment=Alignment(horizontal="left",vertical="center")
ws.row_dimensions[1].height=30

ws.merge_cells("A2:K2")
ws["A2"]="口径：订单日汇率折算；退款归原订单月；件数按 sale_id 截断。金额单位：USD / CNY。制表：彭文茜 / 202471019"
ws["A2"].font=Font(name="微软雅黑",size=9,color="4A5A5F"); ws["A2"].fill=PatternFill("solid",fgColor=LIGHT)
ws.row_dimensions[2].height=22

heads=["序号","销售单号","销售日期","件数","单价\n(USD)","销售额\n(USD)","订单日\n汇率","GMV\n(CNY)","广告费\n(USD)","广告费\n(CNY)","单笔广告\n占比"]
for j,h in enumerate(heads,1):
    c=ws.cell(row=3,column=j,value=h)
    c.font=Font(name="微软雅黑",size=9,bold=True,color="FFFFFF"); c.fill=PatternFill("solid",fgColor=NAVY)
    c.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True); c.border=B
ws.row_dimensions[3].height=34

r0=4
for i,x in enumerate(D["rows"]):
    r=r0+i
    ws.cell(r,1,i+1)
    ws.cell(r,2,x["sale_id"])
    ws.cell(r,3,x["date"])
    ws.cell(r,4,x["units"])
    ws.cell(r,5,x["unit_price_local"])
    ws.cell(r,6,f"=D{r}*E{r}")
    ws.cell(r,7,x["rate"])
    ws.cell(r,8,f"=ROUND(F{r}*G{r},2)")
    ws.cell(r,9,x["ad_spend_local"])
    ws.cell(r,10,f"=ROUND(I{r}*G{r},2)")
    ws.cell(r,11,f"=I{r}/F{r}")
    for j in range(1,12):
        c=ws.cell(r,j); c.border=B; c.font=Font(name="微软雅黑",size=9)
        c.alignment=Alignment(horizontal="center" if j not in (2,) else "left",vertical="center")
        if j in (5,6,9): c.number_format='#,##0.00'
        if j in (7,): c.number_format='0.0000'
        if j in (8,10): c.number_format='#,##0.00'
        if j==11: c.number_format='0.00%'

tr=r0+len(D["rows"])
ws.cell(tr,1,"合计").font=Font(name="微软雅黑",size=9,bold=True)
ws.merge_cells(start_row=tr,start_column=1,end_row=tr,end_column=3)
ws.cell(tr,1).alignment=Alignment(horizontal="center")
for j,f in [(4,"=SUM(D4:D12)"),(6,"=SUM(F4:F12)"),(8,"=ROUND(SUMPRODUCT(F4:F12,G4:G12),2)"),(9,"=SUM(I4:I12)"),(10,"=ROUND(SUMPRODUCT(I4:I12,G4:G12),2)"),(11,"=J13/H13")]:
    ws.cell(tr,j,f)
for j in range(1,12):
    c=ws.cell(tr,j); c.border=B; c.fill=PatternFill("solid",fgColor=GREEN); c.font=Font(name="微软雅黑",size=9,bold=True)
    c.alignment=Alignment(horizontal="center",vertical="center")
    if j in (4,): c.number_format='#,##0'
    if j in (6,8,9,10): c.number_format='#,##0.00'
    if j==11: c.number_format='0.00%'

# 汇总区
start=tr+3
ws.merge_cells(start_row=start,start_column=1,end_row=start,end_column=3)
c=ws.cell(start,1,"四个核心指标（月度）"); c.font=Font(name="微软雅黑",size=11,bold=True,color="FFFFFF"); c.fill=PatternFill("solid",fgColor=NAVY)
ws.cell(start,4,"计算式").font=Font(name="微软雅黑",size=9,bold=True)
ws.cell(start,5,"结果").font=Font(name="微软雅黑",size=9,bold=True)
for j in range(1,6):
    ws.cell(start,j).border=B; ws.cell(start,j).fill=PatternFill("solid",fgColor=NAVY if j<=3 else GREEN)
    ws.cell(start,j).font=Font(name="微软雅黑",size=9,bold=True,color="FFFFFF" if j<=3 else NAVY)
ws.merge_cells(start_row=start,start_column=4,end_row=start,end_column=4)
ws.merge_cells(start_row=start,start_column=5,end_row=start,end_column=6)

items=[
 ("① GMV（CNY）","Σ 每笔销售额×汇率","=H13",'#,##0.00'),
 ("② 广告占比","Σ广告CNY ÷ ΣGMV","=J13/H13",'0.00%'),
 ("③ 退款率（件数）","3 ÷ 149","=3/D13",'0.000%'),
 ("④ 退款率（金额）","862.83 ÷ 41,359.75","=862.83/H13",'0.000%'),
]
for k,(name,formula,val,fmt) in enumerate(items):
    r=start+1+k
    ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=2)
    ws.cell(r,1,name).font=Font(name="微软雅黑",size=9,bold=True)
    ws.cell(r,3,"")
    ws.merge_cells(start_row=r,start_column=3,end_row=r,end_column=4)
    ws.cell(r,3,formula).font=Font(name="微软雅黑",size=8,color="4A5A5F")
    ws.merge_cells(start_row=r,start_column=5,end_row=r,end_column=6)
    ws.cell(r,5,val).font=Font(name="微软雅黑",size=10,bold=True)
    ws.cell(r,5).number_format=fmt
    for j in range(1,7): ws.cell(r,j).border=B; ws.cell(r,j).alignment=Alignment(horizontal="left" if j<=4 else "center",vertical="center")
    ws.row_dimensions[r].height=22

# 补充核对区
r=start+5
ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=6)
c=ws.cell(r,1,"辅助核对（不改变主口径）"); c.font=Font(name="微软雅黑",size=10,bold=True,color=NAVY); c.fill=PatternFill("solid",fgColor=GREEN)
for j in range(1,7): ws.cell(r,j).border=B
extra=[
 ("销量（件）","Σ 件数","=D13",'#,##0'),
 ("本地销售额（USD）","Σ 销售额","=F13",'#,##0.00'),
 ("广告费（USD）","Σ 广告费","=I13",'#,##0.00'),
 ("广告费（CNY）","Σ 广告费×汇率","=J13",'#,##0.00'),
 ("退款件数（件）","S005765 2 件 + S005768 1 件","=3",'#,##0'),
 ("退款金额（USD）","82.34 + 36.36","=118.70",'#,##0.00'),
 ("退款金额（CNY）","610.47 + 252.36","=862.83",'#,##0.00'),
 ("月末汇率口径 GMV","41,359.75 + 117.74","=41477.49",'#,##0.00'),
 ("月末汇率与订单日差额","月末 GMV − 订单日 GMV","=E29-H13",'#,##0.00'),
]
for k,(name,formula,val,fmt) in enumerate(extra):
    rr=r+1+k
    ws.merge_cells(start_row=rr,start_column=1,end_row=rr,end_column=2); ws.cell(rr,1,name)
    ws.merge_cells(start_row=rr,start_column=3,end_row=rr,end_column=4); ws.cell(rr,3,formula)
    ws.merge_cells(start_row=rr,start_column=5,end_row=rr,end_column=6); ws.cell(rr,5,val); ws.cell(rr,5).number_format=fmt
    for j in range(1,7):
        ws.cell(rr,j).border=B; ws.cell(rr,j).font=Font(name="微软雅黑",size=9)
        ws.cell(rr,j).alignment=Alignment(horizontal="left" if j<=4 else "center",vertical="center")

widths={"A":6,"B":10,"C":10,"D":6,"E":8,"F":10,"G":8,"H":11,"I":8,"J":10,"K":9}
for k,v in widths.items(): ws.column_dimensions[k].width=v
ws.freeze_panes="A4"
ws.print_area="A1:K30"
ws.page_setup.orientation="landscape"
ws.page_setup.paperSize=ws.PAPERSIZE_A4
ws.page_setup.fitToWidth=1
ws.page_setup.fitToHeight=1
ws.sheet_properties.pageSetUpPr.fitToPage=True
ws.print_options.horizontalCentered=True
ws.sheet_view.showGridLines=False

# 退货明细
w2=wb.create_sheet("退货明细")
w2.merge_cells("A1:F1"); w2["A1"]="P003 / Amazon-US / 2025-09 退货明细（归原订单月）"
w2["A1"].font=Font(name="微软雅黑",size=13,bold=True,color="FFFFFF"); w2["A1"].fill=PatternFill("solid",fgColor=NAVY)
w2["A1"].alignment=Alignment(horizontal="left",vertical="center"); w2.row_dimensions[1].height=28
heads2=["退货单号","销售单号","退货日期","退货件数","退款金额(USD)","退款金额(CNY)"]
for j,h in enumerate(heads2,1):
    c=w2.cell(3,j,h); c.font=Font(name="微软雅黑",size=9,bold=True,color="FFFFFF"); c.fill=PatternFill("solid",fgColor=NAVY); c.border=B; c.alignment=Alignment(horizontal="center",wrap_text=True)
rows2=[("R0401","S005765","2025-10-11",2,82.34,610.47),("R0402","S005768","2025-10-12",1,36.36,252.36)]
for i,x in enumerate(rows2):
    for j,v in enumerate(x,1):
        c=w2.cell(4+i,j,v); c.border=B; c.font=Font(name="微软雅黑",size=9); c.alignment=Alignment(horizontal="center")
        if j in (5,6): c.number_format='#,##0.00'
for j in range(1,7):
    c=w2.cell(6,j,"合计" if j==1 else ("=SUM(D4:D5)" if j==4 else ("=SUM(E4:E5)" if j==5 else ("=SUM(F4:F5)" if j==6 else ""))))
    c.border=B; c.fill=PatternFill("solid",fgColor=GREEN); c.font=Font(name="微软雅黑",size=9,bold=True); c.alignment=Alignment(horizontal="center")
    if j in (5,6): c.number_format='#,##0.00'
w2["A8"]="说明：两笔退货均发生在 2025-10，主口径按原订单月 2025-09 回填，因此 2025-09 退款率为 3/149=2.013%（件数）。"
w2.merge_cells("A8:F8"); w2["A8"].font=Font(name="微软雅黑",size=9,color="4A5A5F"); w2["A8"].alignment=Alignment(wrap_text=True,vertical="top")
w2.row_dimensions[8].height=34
for k,v in {"A":10,"B":11,"C":11,"D":9,"E":14,"F":14}.items(): w2.column_dimensions[k].width=v
w2.sheet_view.showGridLines=False

# 口径说明
w3=wb.create_sheet("口径说明")
w3.merge_cells("A1:B1"); w3["A1"]="手算口径与复核说明"
w3["A1"].font=Font(name="微软雅黑",size=13,bold=True,color="FFFFFF"); w3["A1"].fill=PatternFill("solid",fgColor=NAVY)
notes=[
("1. 样本范围","P003、Amazon-US、订单月 2025-09，共 9 笔销售、149 件；不含 P005/P005B 同款异码（P003 无同款）。"),
("2. GMV","Σ(销售额 USD × 订单日汇率)，订单日汇率取 fx_rates.csv 当日 GBP/USD/SGD 兑 CNY；本切片为 USD，9 月汇率 6.9405—7.4140。"),
("3. 广告占比","Σ广告费(CNY) ÷ Σ销售额(USD)；分子分母币种不同，先把广告费按同一订单日汇率折人民币，再除以美元销售额，量纲为“人民币广告费/美元收入”，报告只把它当相对强度指标，不与其他平台直接比绝对值。"),
("4. 退款率","主口径按订单月归集，两笔退货（10 月发生）回填 2025-09；件数口径 3/149，金额口径 862.83/41,359.75。"),
("5. 月末汇率对照","用 2025-09-30 汇率重算 GMV 为 41,477.49，比订单日口径高 117.74 元（+0.28%），仅作敏感性对照，不进入主口径。"),
("6. 复核","合计行与 20_metrics.json 的 hand 节点逐项一致；Excel 公式可重算，PDF 为锁定版。"),
]
r=3
for k,(a,b) in enumerate(notes):
    w3.cell(r,1,a).font=Font(name="微软雅黑",size=9,bold=True); w3.cell(r,1).alignment=Alignment(vertical="top")
    w3.cell(r,2,b).font=Font(name="微软雅黑",size=9); w3.cell(r,2).alignment=Alignment(wrap_text=True,vertical="top")
    w3.row_dimensions[r].height=46
    r+=1
w3.column_dimensions["A"].width=18; w3.column_dimensions["B"].width=95
w3.sheet_view.showGridLines=False

wb.save(OUT)
print("saved",OUT)
