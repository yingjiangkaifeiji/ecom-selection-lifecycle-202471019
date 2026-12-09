# -*- coding: utf-8 -*-
import os, json
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

ROOT=os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
D=json.load(open(os.path.join(ROOT,"02_分析","中间结果","20_metrics.json"),encoding="utf-8"))
OUT=os.path.join(ROOT,"04_报告","202471019-彭文茜-题目G-一页纸摘要.docx")
BODY,HEAD="宋体","黑体"; NAVY=(31,59,69); GREEN=(91,140,120); GREY=(107,122,126)

doc=Document(); sec=doc.sections[0]
sec.page_width,sec.page_height=Cm(21),Cm(29.7)
sec.top_margin=sec.bottom_margin=Cm(1.5); sec.left_margin=sec.right_margin=Cm(1.8)
st=doc.styles["Normal"]; st.font.name=BODY; st.font.size=Pt(9.6); st.element.rPr.rFonts.set(qn("w:eastAsia"),BODY)

def run(r,font,size,bold=False,color=None):
    r.font.name=font; r.font.size=Pt(size); r.bold=bold
    if color: r.font.color.rgb=RGBColor(*color)
    r._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"),font)
def P(text,size=9.6,bold=False,align=None,after=0,line=1.18,color=None,indent=False,keep=False):
    p=doc.add_paragraph(); pf=p.paragraph_format
    pf.space_before=Pt(1); pf.space_after=Pt(after); pf.line_spacing=line; pf.keep_with_next=keep
    if indent: pf.first_line_indent=Pt(size*2)
    if align is not None: p.alignment=align
    parts=str(text).split("**")
    for i,x in enumerate(parts):
        if x:
            r=p.add_run(x); run(r,BODY,size,(bold or i%2==1),color)
    return p
def H(text,size=11):
    p=doc.add_paragraph(); pf=p.paragraph_format; pf.space_before=Pt(5); pf.space_after=Pt(2); pf.keep_with_next=True
    r=p.add_run(text); run(r,HEAD,size,True,NAVY)
    pPr=p._p.get_or_add_pPr(); pbdr=OxmlElement('w:pBdr'); bottom=OxmlElement('w:bottom')
    bottom.set(qn('w:val'),'single'); bottom.set(qn('w:sz'),'5'); bottom.set(qn('w:space'),'1'); bottom.set(qn('w:color'),'1F3B45')
    pbdr.append(bottom); pPr.append(pbdr)
def shade(cell,color="EAF1EE"):
    tcPr=cell._tc.get_or_add_tcPr(); el=OxmlElement("w:shd"); el.set(qn("w:fill"),color); tcPr.append(el)
def cell(c,runs,align=WD_ALIGN_PARAGRAPH.CENTER,fs=9.2):
    c.text=""; p=c.paragraphs[0]; p.alignment=align
    p.paragraph_format.space_before=Pt(1); p.paragraph_format.space_after=Pt(1); p.paragraph_format.line_spacing=1.0
    for txt,bold,col in runs:
        r=p.add_run(txt); run(r,BODY,fs,bold,col)

# header
p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.LEFT; p.paragraph_format.space_before=Pt(0); p.paragraph_format.space_after=Pt(0)
r=p.add_run("跨境电商选品与商品生命周期 · 一页纸摘要"); run(r,HEAD,17,True,NAVY)
p=doc.add_paragraph(); p.paragraph_format.space_before=Pt(2); p.paragraph_format.space_after=Pt(3)
r=p.add_run("官方发放数据 2025-06—2026-11（TikTok 延展至 2027-02）｜180 个 SKU-平台｜彭文茜 202471019｜题目 G"); run(r,BODY,8.4,False,GREY)

P("**问题：**销售额在涨、利润没跟上。三个平台用 USD/SGD/GBP 结算，同一商品编码不一致，退货又常跨月；按当天汇率拼表，规模排名与利润排名对不上。管理层要回答：哪些商品加码、哪些清仓，广告预算投哪个平台/品类，以及汇率、退款归属、增量数据变化后结论是否还成立。",size=9.5,after=2)
P("**做法：**官方 5 张主表 + 2 张增量表；逐笔订单日汇率折 CNY、P005B→P005 合并、退货按 sale 截断并归原订单月；贡献=净 GMV−商品成本−广告（未扣佣金/履约）。手算 P003/Amazon-US/2025-09 四方对账 10 项差异为 0；180 行评分卡 + 近 6 个月生命周期规则；离线看板 4 类筛选、6 图 1 表。",size=9.5,after=3)

# KPI table
k=D["kpi_base"]
t=doc.add_table(rows=1,cols=5); t.alignment=WD_TABLE_ALIGNMENT.CENTER; t.autofit=False
vals=[("GMV",f"{k['gmv']/1e4:,.1f}","万元 · 未扣退款"),("净贡献",f"{k['contrib']/1e4:,.1f}",f"万元 · 贡献率 {k['margin']*100:.2f}%"),("退款率",f"{k['refund_rate']*100:.2f}%","金额口径"),("广告占比",f"{k['ad_rate']*100:.2f}%","广告/GMV"),("期末库存",f"{D['inventory_gap']['stock_value']/1e4:,.2f}","万元 · 40/60 SKU")]
for i,(a,b,c) in enumerate(vals):
    cl=t.rows[0].cells[i]; shade(cl); cl.text=""
    p1=cl.paragraphs[0]; p1.alignment=WD_ALIGN_PARAGRAPH.CENTER
    p1.paragraph_format.space_before=Pt(2); p1.paragraph_format.space_after=Pt(0); p1.paragraph_format.line_spacing=1.0
    r=p1.add_run(a); run(r,BODY,8,False,GREY)
    p2=cl.add_paragraph(); p2.alignment=WD_ALIGN_PARAGRAPH.CENTER
    p2.paragraph_format.space_before=Pt(1); p2.paragraph_format.space_after=Pt(0); p2.paragraph_format.line_spacing=1.0
    r=p2.add_run(b); run(r,HEAD,14,True,NAVY)
    p3=cl.add_paragraph(); p3.alignment=WD_ALIGN_PARAGRAPH.CENTER
    p3.paragraph_format.space_before=Pt(0); p3.paragraph_format.space_after=Pt(2); p3.paragraph_format.line_spacing=1.0
    r=p3.add_run(c); run(r,BODY,7.5,False,GREY)
for i,w in enumerate([3.2,3.2,3.2,3.2,3.3]):
    t.columns[i].width=Cm(w); t.rows[0].cells[i].width=Cm(w)

H("五个发现")
findings=[
("1. 平台利润错位。","TikTok GMV 占 33.54%、贡献率 50.08%（最低），广告 7.68%、退款 3.94% 均最高；Shopee 规模第三，贡献率 53.21%、广告 4.69% 最优；Amazon 居中（51.68%）。差距不能全归因于“平台抽成”，但 TikTok 应先修退货/履约，再扩量。"),
("2. 延展后份额跳升是覆盖假象。","并入 2026-12—2027-02 后 TikTok naive 份额 33.54%→47.13%，但新增 3 个月只有 TikTok 有数据；同口径仍是 33.54%。对外只能报“同口径 18 个月”。"),
("3. 2027-01 增长主要来自 GBP 升值。","实际 GMV 1,149,819 元，固定 9.1 为 1,091,203（+5.37%）；月末 10.101 再高 5.34%；销量 6,117 件，环比 −6.48%，固定汇率 GMV 环比 −8.30%。"),
("4. 高广告强度没有买来利润。","广告占比>12% 的 35 个 SKU-平台只占 6 个月 GMV 8.51%，贡献率中位数 36.67%，低于全体 49.11%；广告占比中位数 16.53%。"),
("5. 退款主因是物流与尺码，不是质量。","物流损坏 24.14% + 尺码 17.13% = 41.27%；质量 17.90%。户外/家居大件应优先改包装与尺寸信息，而不是全检。"),
]
for a,b in findings:
    P("**"+a+"**"+b,size=9.4,after=1.5,indent=False)

H("建议")
recs=[
("① TikTok 设广告占比上限 7%，预算向 Shopee 的 13 个加推 SKU 倾斜；TikTok 先修退货/履约，再谈扩量。","按基础期 TikTok GMV，广告每降 1 个百分点约释放 4.49 万元贡献；不要用月末汇率做经营考核。"),
("② 把“广告占比>12% 且贡献率<40%”列入停投/降预算清单；加推只给自然贡献率≥50%、广告占比≤7% 的 SKU。","35 个高广告行若压到 12%，6 个月约释放 1.9 万元贡献；不追求“投得多=增长快”。"),
("③ 户外/家居大件加强包装、补尺寸图/实拍；尺码类补尺码表；质量抽检保持常规。","物流+尺码各降 5 个百分点，按 48.4 万元退款额估算可减少约 4.8 万元退款。"),
]
for a,b in recs:
    P("**"+a+"**",size=9.4,after=0,indent=False)
    P(b,size=9.4,after=1.5,color=GREY)

H("边界")
P("贡献毛利未扣平台佣金/履约/支付手续费，不等于净利润；库存仅 40/60 SKU 有快照，缺失 20 个占近 6 月 GMV 31.43%，不估算；延展期退货只到 2026-12，退款率 2.88% 低估；外部采集 6 条仅用于假设，TikTok Shop UK 未采集；生命周期阈值为规则而非因果。",size=8.8,color=GREY,after=1)
P("数据：课程发放包题目 G；完整口径、图表、对账与 AI 纠错见《分析报告》与 05_过程材料；看板：03_应用/跨境选品与生命周期看板.html。",size=8.2,color=GREY)

doc.save(OUT)
print(OUT)
