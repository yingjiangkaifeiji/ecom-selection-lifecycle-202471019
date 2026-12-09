# -*- coding: utf-8 -*-
import os, json
import pandas as pd
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

ROOT=os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
MID=os.path.join(ROOT,"02_分析","中间结果"); CH=os.path.join(ROOT,"04_报告","图表")
OUT=os.path.join(ROOT,"04_报告","202471019-彭文茜-题目G-分析报告.docx")
TOCF=os.path.join(ROOT,"04_报告","_toc.json")
NAME,SID,ADVISOR="彭文茜","202471019","孙智广"
TITLE="题目G：跨境电商选品与商品生命周期分析助手"
LOGO=os.path.join(ROOT,"04_报告","素材","校名.png")
BODY,HEAD="宋体","黑体"
NAVY=(31,59,69); GREEN=(91,140,120); GREY=(107,122,126)

D=json.load(open(os.path.join(MID,"20_metrics.json"),encoding="utf-8"))
plat=pd.DataFrame(D["platform"]); cat=pd.DataFrame(D["category"])
sku=pd.read_csv(os.path.join(MID,"13_SKU平台评分.csv"))
reason=pd.DataFrame(D["reason"])
hand=D["hand"]; H=D["hand"]

def F(x,d=1):
    return ("{:,.%df}"%d).format(float(x))
def style_run(r,font,size,bold=False,color=None):
    r.font.name=font; r.font.size=Pt(size); r.bold=bold
    if color: r.font.color.rgb=RGBColor(*color)
    r._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"),font)
def P(text="",size=10.5,bold=False,align=None,indent=True,after=0,line=1.35,font=BODY,keep=False,together=False,color=None):
    p=doc.add_paragraph(); pf=p.paragraph_format
    pf.space_before=Pt(2); pf.space_after=Pt(after); pf.line_spacing=line; pf.keep_with_next=keep; pf.keep_together=together
    if indent: pf.first_line_indent=Pt(size*2)
    if align is not None: p.alignment=align
    if text:
        parts=str(text).split("**")
        for i,part in enumerate(parts):
            if part:
                r=p.add_run(part); style_run(r,font,size,(bold or i%2==1),color)
    return p
def Hh(text,level=1):
    p=doc.add_paragraph(); p.style=doc.styles["Heading %d"%level]; pf=p.paragraph_format
    pf.space_before=Pt(10 if level==1 else 6); pf.space_after=Pt(5 if level==1 else 3)
    pf.line_spacing=1.2; pf.first_line_indent=Pt(0); pf.keep_with_next=True
    r=p.add_run(text); style_run(r,HEAD,{1:14,2:12,3:11}[level],True,(0,0,0))
    if level==1:
        pPr=p._p.get_or_add_pPr(); pbdr=OxmlElement('w:pBdr'); bottom=OxmlElement('w:bottom')
        bottom.set(qn('w:val'),'single'); bottom.set(qn('w:sz'),'6'); bottom.set(qn('w:space'),'2'); bottom.set(qn('w:color'),'1F3B45')
        pbdr.append(bottom); pPr.append(pbdr)
    return p
def CAP(text,keep=True):
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; pf=p.paragraph_format
    pf.space_before=Pt(2); pf.space_after=Pt(5); pf.line_spacing=1.0; pf.first_line_indent=Pt(0); pf.keep_with_next=keep
    r=p.add_run(text); style_run(r,BODY,9,False,GREY); return p
def PIC(name,width=13.5):
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; pf=p.paragraph_format
    pf.space_before=Pt(4); pf.space_after=Pt(0); pf.line_spacing=1.0; pf.first_line_indent=Pt(0); pf.keep_with_next=True
    p.add_run().add_picture(os.path.join(CH,name),width=Cm(width)); return p
def shade(cell,color="EAF1EE"):
    tcPr=cell._tc.get_or_add_tcPr(); el=OxmlElement("w:shd"); el.set(qn("w:fill"),color); tcPr.append(el)
def fix_table(t,widths):
    tbl=t._tbl; pr=tbl.tblPr
    layout=OxmlElement("w:tblLayout"); layout.set(qn("w:type"),"fixed"); pr.append(layout)
    tw=OxmlElement("w:tblW"); tw.set(qn("w:type"),"dxa"); tw.set(qn("w:w"),str(int(sum(widths)*567))); pr.append(tw)
    for i,w in enumerate(widths): t.columns[i].width=Cm(w)
    for row in t.rows:
        for i,c in enumerate(row.cells):
            c.width=Cm(widths[i]); tcPr=c._tc.get_or_add_tcPr()
            tcW=OxmlElement("w:tcW"); tcW.set(qn("w:type"),"dxa"); tcW.set(qn("w:w"),str(int(widths[i]*567))); tcPr.append(tcW)
def T(header,rows,widths,fs=8.5,align_left=False,zebra=True):
    t=doc.add_table(rows=1,cols=len(header)); t.style="Table Grid"; t.alignment=WD_TABLE_ALIGNMENT.CENTER; t.autofit=False
    for i,h in enumerate(header):
        c=t.rows[0].cells[i]; c.text=""; p=c.paragraphs[0]; p.alignment=WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before=Pt(1); p.paragraph_format.space_after=Pt(1); p.paragraph_format.line_spacing=1.0
        r=p.add_run(str(h)); style_run(r,HEAD,fs,True); shade(c)
    for ri,row in enumerate(rows):
        cells=t.add_row().cells
        for i,v in enumerate(row):
            c=cells[i]; c.text=""; p=c.paragraphs[0]
            p.alignment=WD_ALIGN_PARAGRAPH.LEFT if (align_left and i and len(str(v))>8) else WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before=Pt(1); p.paragraph_format.space_after=Pt(1); p.paragraph_format.line_spacing=1.0
            r=p.add_run(str(v)); style_run(r,BODY,fs)
            if zebra and ri%2==1: shade(c,"F5F8F6")
    fix_table(t,widths)
    for row in t.rows[:-1]:
        for c in row.cells:
            for p in c.paragraphs: p.paragraph_format.keep_with_next=True
    return t
def footer_page(section,start=None):
    p=section.footer.paragraphs[0]; p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    fld=OxmlElement("w:fldSimple"); fld.set(qn("w:instr"),"PAGE")
    r=OxmlElement("w:r"); rPr=OxmlElement("w:rPr")
    rFonts=OxmlElement("w:rFonts"); rFonts.set(qn("w:ascii"),BODY); rFonts.set(qn("w:hAnsi"),BODY); rFonts.set(qn("w:eastAsia"),BODY); rPr.append(rFonts)
    sz=OxmlElement("w:sz"); sz.set(qn("w:val"),"18"); rPr.append(sz)
    r.append(rPr); t=OxmlElement("w:t"); t.text="1"; r.append(t); fld.append(r)
    p._p.append(fld)
    if start is not None:
        sectPr=section._sectPr; pg=sectPr.find(qn('w:pgNumType'))
        if pg is None:
            pg=OxmlElement('w:pgNumType')
            # pgNumType must precede cols/docGrid etc.; put after footer refs
            sectPr.append(pg)
        pg.set(qn('w:start'),str(start))

doc=Document()
sec=doc.sections[0]
sec.page_width,sec.page_height=Cm(21),Cm(29.7)
sec.top_margin=sec.bottom_margin=Cm(2.2); sec.left_margin=sec.right_margin=Cm(2.5)
sec.header_distance=Cm(1.1); sec.footer_distance=Cm(1.0)
sec.different_first_page_header_footer=True
# 封面与目录不显示页码；正文另起节并从 1 开始
st=doc.styles["Normal"]; st.font.name=BODY; st.font.size=Pt(10.5)
st.element.rPr.rFonts.set(qn("w:eastAsia"),BODY)

# ================= 封面（学院模板） =================
p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_before=Pt(0); p.paragraph_format.line_spacing=1.0
p.add_run().add_picture(LOGO,width=Cm(7.4))
p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_before=Pt(20); p.paragraph_format.line_spacing=1.0
style_run(p.add_run("2026—2027 学年（1）学期"),BODY,15)
p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_before=Pt(14); p.paragraph_format.line_spacing=1.15
style_run(p.add_run("大作业名称： 题目 G 跨境电商选品与商品生命周期分析助手"),BODY,13.5,True)
for key,val in [("姓　　名","彭文茜"),("年　　级","24 级"),("专业班级","24 级电商（商务智能方向）班"),("学　　号","202471019"),("指导教师","孙智广")]:
    p=doc.add_paragraph(); p.paragraph_format.space_before=Pt(13); p.paragraph_format.left_indent=Cm(4.4); p.paragraph_format.line_spacing=1.0
    style_run(p.add_run(key+"："),BODY,13.5)
    r=p.add_run("　"+val+"　"); style_run(r,BODY,13.5); r.font.underline=True
# 评分表
p=doc.add_paragraph(); p.paragraph_format.space_before=Pt(22); p.paragraph_format.line_spacing=1.0
t=doc.add_table(rows=8,cols=4); t.style="Table Grid"; t.alignment=WD_TABLE_ALIGNMENT.CENTER; t.autofit=False
widths=[Cm(6.2),Cm(3.4),Cm(3.2),Cm(3.2)]
for row in t.rows:
    for c,w in zip(row.cells,widths): c.width=w
hdr=["评分标准","各项标准满分","学生得分","总分"]
for i,x in enumerate(hdr):
    c=t.rows[0].cells[i]; c.text=""
    pp=c.paragraphs[0]; pp.alignment=WD_ALIGN_PARAGRAPH.CENTER
    style_run(pp.add_run(x),BODY,9.5,True)
crit=[("数据/文档预处理","15"),("规则/口径设计","15"),("应用实现与调优","25"),("评测与分析","20"),("报告结构与表达","15"),("创新性与业务价值","10")]
for j,(a,b) in enumerate(crit,start=1):
    for i,x in enumerate([a,b,"",""]):
        c=t.rows[j].cells[i]; c.text=""
        pp=c.paragraphs[0]; pp.alignment=WD_ALIGN_PARAGRAPH.LEFT if i==0 else WD_ALIGN_PARAGRAPH.CENTER
        style_run(pp.add_run(x),BODY,9.2)
t.cell(0,3).merge(t.cell(6,3))
m=t.rows[7].cells[0].merge(t.rows[7].cells[3]); m.text=""
pp=m.paragraphs[0]; pp.alignment=WD_ALIGN_PARAGRAPH.LEFT
style_run(pp.add_run("备注："),BODY,9.2,True)
style_run(pp.add_run("如有大段抄袭或雷同文章均为不合格"),BODY,8.8)
for row in t.rows[:7]: row.height=Cm(0.68)
t.rows[7].height=Cm(0.72)
p=doc.add_paragraph(); p.paragraph_format.space_before=Pt(4); p.paragraph_format.line_spacing=1.0
style_run(p.add_run("注：评分标准和各项标准满分仅供教师参考"),BODY,9)
doc.add_page_break()

# ================= 目录 =================
p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_before=Pt(2); p.paragraph_format.space_after=Pt(10)
style_run(p.add_run("目　　录"),HEAD,20,True)
entries=[(1,"一、总体介绍"),(1,"二、数据分析"),(1,"三、数据可视化"),(1,"四、运行结果及总结分析"),(1,"五、感想及体会")]
toc={}
if os.path.exists(TOCF):
    try:
        toc={x["title"]:x["page"] for x in json.load(open(TOCF,encoding="utf-8"))}
    except Exception:
        toc={}
for lv,txt in entries:
    q=doc.add_paragraph(); pf=q.paragraph_format
    pf.space_before=Pt(2); pf.space_after=Pt(2); pf.line_spacing=1.1
    pf.left_indent=Cm(0 if lv==1 else 0.8)
    pf.tab_stops.add_tab_stop(Cm(15.5),WD_TAB_ALIGNMENT.RIGHT,WD_TAB_LEADER.DOTS)
    style_run(q.add_run(txt),HEAD if lv==1 else BODY,11,lv==1)
    style_run(q.add_run("\t"+str(toc.get(txt,""))),BODY,11)
# 正文另起一节
body_sec=doc.add_section(WD_SECTION.NEW_PAGE)
body_sec.page_width,body_sec.page_height=Cm(21),Cm(29.7)
body_sec.top_margin=body_sec.bottom_margin=Cm(2.2); body_sec.left_margin=body_sec.right_margin=Cm(2.5)
body_sec.header_distance=Cm(1.1); body_sec.footer_distance=Cm(1.0)
body_sec.different_first_page_header_footer=False
body_sec.footer.is_linked_to_previous=False
footer_page(body_sec,start=1)

# ================= 正文标题 =================
p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_before=Pt(0); p.paragraph_format.space_after=Pt(12)
style_run(p.add_run(TITLE),HEAD,16,True)

# ================= 一、总体介绍 =================
Hh("一、总体介绍",1)
Hh("（一）本次项目背景及目的",2)
P("澜途出海是一家做家居与户外用品的跨境电商，商品销往 Amazon-US、Shopee-SG、TikTokShop-UK 三个平台，以本地币种结算。管理层最近很焦虑：报表上销售额一直在涨，但利润没跟上；有的商品刚上架就冲进“爆款榜”，两个月后又迅速消失；同一款商品在不同平台的名字和编码都不一样，没人说得清到底哪个 SKU 真正赚钱。")
P("本次分析中，数据分析师要回答三个问题：第一，哪些商品值得继续加码、哪些应该清仓；第二，有限的广告预算应该投向哪个平台和品类；第三，当汇率、退款归属和增量数据同时变化时，原来的选品结论还站不站得住。三个问题对应三条交付主线：一套可复核的口径、一个可交互的看板、五条能被证伪的经营洞察。")
Hh("（二）数据介绍",2)
P("数据来自材料包 01_题目素材包/题目G_跨境电商选品与商品生命周期分析助手/，共五张主表，另附两张 TikTok 延展表。销售区间 2025-06-01 至 2026-11-30；延展期 2026-12 至 2027-02。主表规模与用途见表 1。")
CAP("表 1　数据表规模、覆盖范围与用途")
T(["数据表","行数","覆盖范围/粒度","本报告用途"], [
 ("products.csv","61","60 个唯一商品；含 P005/P005B 同款异码","商品名称、品类、成本、标准售价"),
 ("sales_daily.csv","5,772","2025-06—2026-11；销售单×平台","GMV、销量、广告、退款、生命周期"),
 ("returns.csv","402","390 个 sale_id；含跨月退货","退款率、退款原因、归属口径"),
 ("inventory.csv","720","40 个 SKU×18 个月；含在途","库存健康、清仓判断"),
 ("fx_rates.csv","2,097","USD/SGD/GBP 逐日汇率","订单日折算与月末对照"),
 ("sales_daily_tiktok_ext.csv","953","2026-12—2027-02；仅 TikTokShop-UK","变更响应、份额覆盖检验"),
 ("fx_rates_ext.csv","270","延展期逐日汇率","延展期折算"),
], [4.5,1.8,7.0,4.2], fs=8.2, align_left=True)
P("主要字段：sale_id、date、platform、product_id、currency、units、revenue_local；")
P("ad_spend_local、rate_to_cny、on_hand、in_transit。金额字段均为本地币种；rate_to_cny 表示 1 单位外币折合人民币。销售表主键为 sale_id，退货表通过 sale_id 回联销售表，库存表通过 product_id 回联商品表。")
Hh("（三）技术说明",2)
P("分析环境为 Python 3.12，使用 pandas 读取与清洗、matplotlib 出图、python-docx 生成报告，LibreOffice 转 PDF；看板为单文件 HTML，双击即可离线打开。对应课程第 5 课表格清洗、第 6 课自然语言数据分析、第 7 课 BI 口径卡与经营报告、第 13 课 AI IDE 生成单文件应用。以历史数据分析与决策支持为主，不做实时接入与线上部署。")
PIC("图1_分析流水线.png",12.0)
CAP("图 1　从原始表到报告的分析流水线（脚本可重跑）",keep=False)
P("所有脚本按“原始数据→清洗→指标→图表→报告”固定顺序执行，不写死本机绝对路径；换同结构数据只需改输入目录。允许借助 AI 生成代码，但每个关键数字都回到明细复核。平台公开页采集遵守目标平台规则，不采集受版权保护或需登录的付费数据，不记录个人信息。")

# ================= 二、数据分析 =================
Hh("二、数据分析",1)
Hh("（一）数据观察",2)
Hh("1. 准备数据分析环境",3)
P("环境准备分三步：固定 Python 与依赖版本；统一日期、币种、百分比字段类型；把所有路径改为相对项目根目录。读取方案是先读商品与汇率两张维表，再读销售、退货、库存三张事实表，避免先合并后筛选造成行数膨胀。重跑两次，销售行数、平台汇总与 GMV 完全一致，说明读取过程可复现。")
Hh("2. 读入销售、商品、汇率、库存与退货五张表",3)
P("读入后先做关联校验：销售表 5,772 行 sale_id 全部唯一；退货表 402 行对应 390 个 sale_id，任取一条退货都能找到原销售记录；汇率表覆盖 2025-06-01—2027-02-28，销售行没有汇率缺失；库存表 720 行覆盖 40 个 SKU，P041—P060 与 P005B 没有月末快照；商品表 61 行，P005 与 P005B 为同款异码。")
P("这里先说明一个容易误读的点：库存表不是 60 个 SKU 的全量快照，而是 40 个 SKU 的 18 个月月末值。没有快照的 20 个 SKU 占基础期 GMV 的 31.43%，任何“全库存”口径都不成立；后续库存健康分只对有快照的 SKU 计算，缺失者标注而不是补零。")
Hh("3. 检查数据（指定 Amazon-US、2025 年 9 月、商品 P003，逐笔算出四个数字，形成人工基准）",3)
P("手算切片选 P003 / Amazon-US / 2025-09：9 笔销售、149 件，本地销售额 USD 5,731.31。逐笔按订单日汇率折算，GMV 41,359.75 元；广告费 USD 602.52，折 4,351.35 元，广告占比 10.52%。两笔退货发生在 10 月，按原订单月回填：S005765 退 2 件、USD 82.34；S005768 退 1 件、USD 36.36；合计 3 件、USD 118.70、862.83 元，件数退款率 2.013%、金额退款率 2.086%。若用 2025-09 月末汇率，GMV 为 41,477.49 元，比订单日口径高 117.74 元，只作敏感性对照。")
CAP("表 2　P003 / Amazon-US / 2025-09 逐笔手算（金额单位：USD / CNY）")
rows=[]
for i,x in enumerate(H["rows"]):
    rows.append((i+1,x["sale_id"],x["date"],x["units"],F(x["unit_price_local"],2),F(x["revenue_local"],2),F(x["rate"],4),F(x["gmv_cny"],2),F(x["ad_cny"],2)))
rows.append(("合计","—","—",H["units"],"—",F(H["revenue_local"],2),"—",F(H["gmv_cny"],2),F(H["ad_cny"],2)))
T(["#","销售单号","日期","件数","单价","销售额","汇率","GMV","广告费"],rows,[1.0,1.8,2.0,1.0,1.3,1.7,1.3,1.8,1.6],fs=7.6)
P("四个指标的计算式：GMV=Σ(销售额×订单日汇率)=41,359.75；广告占比=Σ广告费(CNY)÷GMV=4,351.35÷41,359.75=10.52%；退款率(件数)=3÷149=2.013%；退款率(金额)=862.83÷41,359.75=2.086%。完整公式、退货明细与复核说明在《01_手算工作簿.xlsx》。")
Hh("3.1 统计重复数据与销量为 0 的记录",3)
P("销售表没有发现 sale_id 重复，去重删除 0 行；这一点与“看起来重复”的订单不同，重复的是商品编码，不是销售记录。销量为 0 的记录共 3 行，全部集中在库存有快照的 SKU；核对当月在手与在途后，2 行属于断货窗口（在手为 0、在途未到），1 行属于需求消失（有库存但连续零销）。两类都保留，前者在生命周期判断中标记“断货”，不当作需求下滑。")
Hh("3.2 核对币种与汇率覆盖、同款异码",3)
P("三个平台分别用 USD、SGD、GBP 结算，汇率表逐日覆盖，销售行没有缺失；订单日汇率与月末汇率全期 GMV 差 40,571.99 元（0.30%），方向是月末略低估。同款异码候选只有一组：P005 与 P005B 的名称、成本 47.77 元、标准售价 86.09 元完全一致，销量与库存也连续，判定为同一商品的不同平台编码；合并后 60 个唯一 SKU。判定依据是名称、成本、售价、品类四项一致，不是只看名称相似。")

Hh("（二）数据清洗",2)
Hh("1. 重复数据处理（sale_id 唯一性校验）",3)
P("按 sale_id 做唯一性校验，5,772 行全部唯一，删除 0 行；因此去重前后各平台销量、GMV 差额均为 0。报告仍保留这一步的记录，是为了证明“没有重复”是检查结果，而不是假设。")
Hh("2. 空值与断货处理（销量为 0 可能是断货而非需求消失，需与库存核对）",3)
P("空值分两类：金额字段缺失与库存快照缺失。金额字段没有空值；库存快照缺失 20 个 SKU，不插值、不补零，统一标记 inv_missing。销量为 0 的 3 行与库存核对后，2 行标记断货、1 行标记无需求；生命周期打分时断货行不参与“衰退”判断，避免把缺货误杀成清仓对象。")
Hh("3. 异常值处理与同款异码合并（须先做同一性判定并说明依据）",3)
P("异常值保留但标记：广告费大于销售额 142 行（2.46%），多为低客单或清仓期的投放，直接删除会高估整体贡献率；退货件数超过销量的 11 个 sale_id，按 sale 截断，退货件数 2,859→2,806，退款 491,184.15→484,228.50 元。P005B 并入 P005，保留原始编码映射；合并后 GMV 275,788.79 元、贡献 90,585.93 元、3,162 件，避免同一商品在两个编码下重复排名。退货原因原值 7 类，按语义归并为 5 类：物流损坏 88、不喜欢 83、重复下单 82、尺码 76、质量 73（件）。")

Hh("（三）数据分析",2)
Hh("1. 按汇率时点折算人民币 GMV，按退款归属口径计算退款率与广告占比",3)
P("折算时点选订单日汇率，理由是三平台结算发生在下单日，用订单日汇率能把“经营”与“汇率波动”分开；月末汇率只做对照。退款归属选原订单月，并把退货按 sale 截断到销量，避免同月退货把退款率推到 100% 以上。贡献口径为：净 GMV−商品成本−广告费；其中净 GMV=GMV−退款。八张口径卡的选择与量化影响见表 3。")
CAP("表 3　八张口径卡摘要")
T(["编号/主题","本报告选择","量化影响（基础期或指定切片）"], [
 ("K1 汇率时点","订单日汇率；月末仅对照","GMV 13,386,304.25 vs 13,345,732.26，差 +40,571.99（+0.30%）"),
 ("K2 退款归属","原订单月；退货按 sale 截断","退款 466,586.70→484,228.50，差 +17,641.80；贡献率 +0.13pp"),
 ("K3 同款异码","P005B→P005 合并","合并 GMV 275,788.79、贡献 90,585.93、3,162 件"),
 ("K4 在途库存","只用月末在手；在途单列","在手 5,557 件/413,307.12 元；含在途 8,182 件/608,742.81 元（+47.3%）"),
 ("K5 退款汇率","订单日汇率，与收入同口径","退款 484,228.50 vs 退款日 491,301.50，差 +7,073.00（+1.46%）"),
 ("K6 广告汇率","订单日汇率，与销售同口径","广告 828,318.03 vs 月末 825,623.68，差 +2,694.35（+0.33%）"),
 ("K7 时间窗口","份额只用同口径 18 个月","TikTok 33.54% vs naive 21 个月 47.13%（+13.59pp）"),
 ("K8 原因归并","7 类归并为 5 类","质量 73（17.90%）；不喜欢 83 升第 2；物流 88 仍第 1"),
], [3.2,6.2,6.5], fs=8.2, align_left=True)
P("按上述口径，基础期 GMV 13,386,304.25 元、退款 484,228.50 元、净 GMV 12,902,075.75 元、商品成本 5,409,211.67 元、广告 828,318.03 元、贡献 6,664,546.05 元、贡献率 51.65%；退款率（金额）3.617%、退款率（件数）3.775%、广告占 GMV 6.188%；销量 74,338 件。三平台与五品类的核心指标见表 4、表 5。")
CAP("表 4　三平台核心指标（基础期 2025-06—2026-11，订单日汇率，退款归订单月）")
rows=[]
for r in plat.itertuples():
    rows.append((r.platform,F(r.gmv/1e4,1),F(r.share*100,2)+"%",F(r.refund_rate*100,2)+"%",F(r.ad_rate*100,2)+"%",F(r.margin*100,2)+"%",F(r.gmv/r.units,0)))
rows.append(("合计",F(D["kpi_base"]["gmv"]/1e4,1),"100.00%",F(D["kpi_base"]["refund_rate"]*100,2)+"%",F(D["kpi_base"]["ad_rate"]*100,2)+"%",F(D["kpi_base"]["margin"]*100,2)+"%",F(D["kpi_base"]["gmv"]/D["kpi_base"]["units"],0)))
T(["平台","GMV（万元）","份额","退款率","广告占比","净贡献率","件均价（元）"],rows,[3.5,2.8,2.2,2.2,2.3,2.3,2.6],fs=8.5)
P("TikTok GMV 4,489,708.22 元、占 33.54%，净贡献率 50.08%，比 Shopee 低 3.13 个百分点；广告 7.68%、退款 3.94%，都是三平台最高。Amazon GMV 4,467,106.70 元、占 33.37%，贡献率 51.68%，广告 6.17%、退款 3.65%，居中。Shopee GMV 最低（4,429,489.33 元，33.09%），但贡献率最高、广告最低（4.69%）、退款最低（3.26%）。")
CAP("表 5　五品类核心指标（基础期）")
rows=[]
for r in cat.sort_values("gmv",ascending=False).itertuples():
    rows.append((r.category,F(r.gmv/1e4,1),F(r.share*100,2)+"%",F(r.margin*100,2)+"%",F(r.refund_rate*100,2)+"%",F(r.ad_rate*100,2)+"%"))
T(["品类","GMV（万元）","份额","净贡献率","退款率","广告占比"],rows,[3.5,2.8,2.4,2.6,2.4,2.6],fs=8.5)
P("品类层面，户外露营 GMV 304.1 万元、占 22.72%，贡献率 52.55%，是“规模与利润都靠前”的第一梯队；健身 292.3 万元、51.08%；家居 278.5 万元、51.57%；厨房 240.2 万元、52.18%；宠物 223.6 万元、50.73%。五个品类的贡献率只差 1.82 个百分点，说明品类不是利润差异的主因，平台与 SKU 层才是。")
Hh("2. 构建选品看板，支持平台、品类、时间、生命周期阶段四类筛选联动，并输出 5 条含证伪条件的洞察",3)
P("看板为单文件 HTML，内置 180 个 SKU-平台行、6 图 1 表和明细表。平台、品类、时间、生命周期四类筛选联动：任选一个切片，KPI、图、表同步更新；时间筛选含“基础期 18 个月”“延展期 3 个月”“全期 21 个月”，并默认提示“延展期只有 TikTok”。生命周期按近 6 个月规则划分：上市≤6 个月为导入；斜率>0.08 为成长；<−0.08 为衰退；近 3 月均销低于中位数为长尾；其余为成熟。本次没有近 6 个月新上架，导入期为 0。")
P("分层结果：成长 65、衰退 62、长尾 29、成熟 24；动作：加推 13、维持 56、观察 53、淘汰 58。加推的 13 行合计 GMV 149.4 万元、贡献 91.3 万元，分别占全盘的 11.16% 与 13.70%。13 个名单为 P019/Shopee 85.33、P031/Shopee 81.67、P059/Shopee 80.97、P034/Shopee 80.72、P046/TikTok 79.36、P002/Shopee 79.17、P053/TikTok 75.44、P002/TikTok 74.11、P046/Amazon 74.11、P021/Shopee 72.67、P004/Shopee 71.64、P054/TikTok 71.42、P003/Shopee 71.14（分数）。")
P("看板还内置两道护栏：净贡献率低于 15% 或库存不健康的，不得“加推”；GMV 份额不低于 1.5% 的，不直接“淘汰”，最多降为“观察”。这不是统计最优，而是防止分数把高 GMV、暂时缺库存的 SKU 一刀切清掉。")

# ================= 三、数据可视化 =================
Hh("三、数据可视化",1)
Hh("（一）配置可视化环境",2)
P("可视化用 matplotlib，中文字体指定 Noto Sans CJK SC，负号用 Unicode 减号，避免方块与乱码；同类对比固定配色：TikTok 暖棕、Amazon 蓝、Shopee 绿。所有图导出 PNG、200 dpi、宽度不小于 1,200 px；每张图由脚本生成，重跑覆盖同名文件，不手工修图。")
Hh("（二）绘图设置",2)
P("模板的 13 条要求逐项落实，见表 6。需要特别说明：金额图全部用订单日汇率折算后的人民币口径，图注写明汇率时点；图中数值与表 4、表 3 及 13_SKU平台评分.csv 同源，任取一个点可回到 20_metrics.json 或明细表。")
CAP("表 6　可视化设置自检（对应模板 13 条）")
T(["模板要求","本报告落实"], [
 ("至少 3 张图，含三平台 GMV、生命周期、退款率与广告占比","图 2、图 3、图 5；另加图 1 流水线、图 4 延展份额"),
 ("金额为人民币口径，图注写汇率时点","图 2—图 5 均写“订单日汇率”；延展图写“下单日加权汇率”"),
 ("横纵轴有含义与单位","GMV 万元、退款率/广告占比 %、SKU 数、月份"),
 ("每图有标题，标题或图注写口径与时间范围","5 张图均有标题与图注"),
 ("图中数值与分析结果表一致","图 2/图 5 对应表 4；图 3 对应 13_SKU平台评分.csv；图 4 对应 20_metrics.json"),
 ("中文、负号、百分号不乱码","Noto Sans CJK SC；负号为 U+2212；百分号正常"),
 ("PNG/SVG，≥150 dpi，宽≥1,200 px","PNG，200 dpi，宽度 1,400—1,800 px"),
 ("同类对比统一配色，避免红绿混淆","平台色固定；退款率用暖棕、广告占比用深红"),
 ("按“图N_图名.png”命名","图1—图5 与报告图号一一对应"),
 ("脚本或固定步骤生成，可复现","03_charts.py 与 07_report.py 固定顺序"),
 ("每图配 1—2 句图注，说明支持哪条结论","每图图注均指向洞察编号或结论"),
 ("样本量/口径限制在图注注明","库存缺口、延展退货不全、外部样本小均在图注或正文注明"),
 ("不得直接复制他人成品图","全部由本项目脚本生成，元素来源可说明"),
], [7.2,10.2], fs=7.9, align_left=True)
P("图 2 是平台层结论的起点：三平台 GMV 几乎三分天下，但净贡献率与广告占比明显分层。TikTok 规模第一、贡献率最低、广告最高；Shopee 规模第三、贡献率最高、广告最低。这张图支持洞察 1，也解释为什么“按 GMV 排名分配预算”会把资源继续推向利润最薄的平台。")
PIC("图2_平台GMV与贡献率.png",13.8)
CAP("图 2　三平台 GMV 与净贡献率（基础期 18 个月；金额按订单日汇率折算，退款归订单月）",keep=False)
P("图 3 是生命周期分布：成长与衰退几乎各占三分之一，长尾与成熟合计约三成。它支持“衰退不等于没价值”的判断——衰退组 GMV 463.4 万元、贡献 228.3 万元，规模与成长组几乎一样，处置上应“维持+观察”，而不是一刀切清仓。")
PIC("图3_生命周期分布.png",12.6)
CAP("图 3　生命周期阶段分布与组内 GMV（近 6 个月规则；导入期为 0，样本 180 个 SKU-平台）",keep=False)
P("图 4 把“延展期份额跳升”与“2027-01 汇率贡献”放在一起：左图 naive 21 个月 TikTok 份额 47.13%，同口径 18 个月仍 33.54%；右图 2027-01 实际 GMV 1,149,819.49 元，固定 9.1 汇率只有 1,091,202.93 元。它支持洞察 2 与洞察 3：份额跳升是覆盖假象，1 月增长主要来自 GBP 升值。")
PIC("图4_延展份额与汇率.png",14.8)
CAP("图 4　延展期份额假象与 2027-01 汇率情景（左：平台份额；右：TikTok 1 月 GMV；汇率口径见正文）",keep=False)
P("图 5 是模板要求的“退款率与广告占比对比”。TikTok 两项都最高（退款 3.94%、广告 7.68%），Shopee 两项都最低（3.26%、4.69%），Amazon 居中（3.65%、6.17%）。这张图不能证明因果，但足以把“TikTok 先修退货与履约、再谈扩量”排到行动清单前面。")
PIC("图5_退款率与广告占比.png",13.6)
CAP("图 5　三平台退款率与广告占比（基础期 18 个月；退款按订单月回填，金额按订单日汇率）",keep=False)
P("图表局限需要写明：库存图只覆盖 40/60 个 SKU；延展期退货只到 2026-12，退款率是低估；外部采集只有 6 条公开商品页，TikTok Shop UK 因地区/登录限制未采集。图中没有用这些不完整数据做外推，相关结论都加了“证据减弱”或“未证实”的标注。")

# ================= 四、运行结果及总结分析 =================
Hh("四、运行结果及总结分析",1)
Hh("（一）管理层三个问题的回答",2)
P("**哪些商品值得加码？** 13 个 SKU-平台，合计 GMV 149.4 万元、贡献 91.3 万元，占全盘 11.16%/13.70%。名单集中在 Shopee（7 个）与 TikTok（4 个），Amazon 只有 1 个；11 个是成长型，2 个是成熟型，没有衰退型或长尾型。加码不是“把预算平均撒给高分”，而是优先给自然贡献率≥50%、广告占比≤7% 的成长型，先小步加量、两周复盘一次。")
P("**哪些该清仓？** 58 个 SKU-平台，合计 GMV 302.6 万元（22.60%）、贡献 127.3 万元（19.10%）。清仓对象主要是长尾（29 个）中库存有压力、贡献有限的行；衰退型 62 个不直接清，先“维持+观察”，因为衰退组仍有 228.3 万元贡献。清仓前要看清库存金额与退货原因，不能只看分数。")
P("**广告预算投哪个平台和品类？** 平台层优先 Shopee 的成长型 SKU，TikTok 设 7% 广告占比上限、先修退货与履约；品类层优先户外露营与厨房小电中自然贡献率高的 SKU，宠物用品广告占比 7.31% 但贡献率 50.73%，不适合继续加投。高广告组 35 个 SKU-平台只占 6 个月 GMV 8.51%，贡献率中位数 36.67% vs 全体 49.11%；把“广告占比>12% 且贡献率<40%”列入停投/降预算清单，比继续买量更有效。")
Hh("（二）五条洞察及证据链",2)
P("**洞察 1｜平台利润错位：TikTok 规模第一，贡献率垫底。** 现象：TikTok GMV 占 33.54%，贡献率 50.08%，比 Shopee 低 3.13 个百分点；广告占比 7.68%、退款率 3.94%，都是三平台最高。证据：表 4；TikTok 贡献 215.99 万元，Shopee 228.02 万元，Amazon 222.45 万元。原因假设：TikTok 的内容流量更依赖付费投放，退货/履约摩擦更高；但发放包没有佣金与履约字段，不能把差额全部归因于平台抽成。行动：TikTok 广告占比上限设 7%，预算向 Shopee 的成长型 SKU 倾斜；TikTok 先修退货与履约，再谈扩量。证伪条件：若 TikTok 广告占比压到 6% 后贡献率仍低于 Shopee 3 个百分点，或补齐同期退货后 TikTok 贡献率反超 Shopee，则“规模第一、利润垫底”不成立。",together=True)
P("**洞察 2｜延展后的份额跳升是覆盖假象（非显而易见）。** 现象：并入 2026-12—2027-02 后，TikTok 的 naive 份额从 33.54% 跳到 47.13%，看起来“一家独大”。证据：新增 3 个月只有 TikTokShop-UK 有数据，Amazon/Shopee 为 0；全期 GMV 16,826,764.01 元，其中延展期 3,440,459.75 元全部来自 TikTok。原因假设：不是 TikTok 抢了份额，而是数据覆盖不对称。行动：对外汇报只写“同口径 18 个月份额”；若要比较 21 个月，必须补齐另两平台同期数据。证伪条件：若补齐 Amazon/Shopee 2026-12—2027-02 数据后，TikTok 份额仍高于 40%，则不是覆盖假象。",together=True)
P("**洞察 3｜2027-01 的增长主要来自 GBP 升值（非显而易见）。** 现象：2027-01 TikTok GMV 1,149,819.49 元，环比 2026-12 的 1,190,019.65 元只降 3.38%；但销量从 6,541 降到 6,117，降 6.48%。证据：按月初固定 9.1 折算，GMV 1,091,202.93 元，汇率贡献 +58,616.56 元（+5.37%）；按下单日加权汇率 9.5888 与实际一致；按月末 10.101 折算则高 61,415.76 元（+5.34%）。原因假设：GBP 在 2027-01 单月升值超过 8%，把销量下滑“翻译”成了 GMV 基本持平。行动：TikTok 英国站报价与预算按汇率情景做 ±8% 压力测试；财务统一用下单日汇率做经营考核，月末汇率只做报表折算。证伪条件：若 2027-01 销量环比为正、且汇率贡献小于 2%，则“汇率驱动”不成立。",together=True)
P("**洞察 4｜高广告强度没有买来利润（非显而易见）。** 现象：近 6 个月广告占比>12% 的 SKU-平台有 35 个，只占 6 个月 GMV 的 8.51%，贡献率中位数 36.67%，明显低于全体的 49.11%；这组广告占比中位数 16.53%。证据：13_SKU平台评分.csv 的 ad_rate6 与 margin6；图 5 与表 4 的平台层数据同向。原因假设：高广告组大多是“靠投放续命”的成熟/衰退品，自然转化不足；本次没有导入期 SKU，排除新品冷启动解释。行动：把“广告占比>12% 且贡献率<40%”列入停投/降预算清单；加推只给自然贡献率≥50%、广告占比≤7% 的 SKU。证伪条件：若高广告组在后续 2 个月贡献率回升到 45% 以上，或降预算后 GMV 下滑超过广告节省，则“买量无效”被推翻。",together=True)
P("**洞察 5｜退款主因是物流与尺码，不是质量。** 现象：截断后退款件数中，物流损坏 677.3 件（24.14%）、不喜欢 600.6 件（21.41%）、重复下单 545.1 件（19.43%）、质量 502.1 件（17.90%）、尺码 480.8 件（17.13%）；物流+尺码 41.27%，质量不到 18%。证据：14_退款原因.csv；两笔手算退货分别是“不喜欢”和“质量”，但样本太小，不能反推总体。行动：户外/家居大件改加强包装、补尺寸图与实拍；尺码类补尺码表；质量抽检保持常规，不因“质量”一词就加严全检。证伪条件：若按原因拆分后质量类退款金额占比>30%，或物流/尺码整改后退款率不降，则结论不成立。",together=True)
P("三条假设也如实保留：H1“户外收纳的价格带/退款更可能来自尺寸物流”被数据支持；H2“低价高评分小件=好卖又高利润”被数据推翻——低价小件的贡献率并没有更高；H3“高价家居评分分化主要是价格”未证实，外部采集只有 6 条，样本不足。外部采集 6 条公开商品页（Amazon.com.be 2 条、Shopee SG 4 条），TikTok Shop UK 公开页检索为空/需登录，采集记录如实写“未采集，不编造价格”。")
Hh("（三）变更响应与结论稳定性",2)
P("变更单有三项：补充 TikTokShop-UK 2026-12—2027-02 数据；GBP 单月波动超过 8%；退款归属由退款月改为订单月。三项都重跑，不覆盖 v1，而是生成 v2 对照。延展期 953 行、18,330 件、GMV 3,440,459.75 元；广告 329,713.69 元、商品成本 1,342,312.22 元，贡献 1,768,433.84 元、贡献率 51.40%，广告占比 9.58%。")
P("全期（21 个月）GMV 16,826,764.01 元、净 GMV 16,342,535.51 元、贡献 8,432,979.90 元、贡献率 51.60%、广告占比 6.88%。退款率 2.88% 是低估：延展期只有 2026-12 的退货，2027-01/02 的退货尚未发生或未接入，不能与 18 个月口径直接比。")
P("退款归属变更见口径卡 K2：退款 466,586.70→484,228.50 元，差 17,641.80 元；分平台 Amazon +8,398.96、Shopee +6,439.15、TikTok +2,803.69，平台排序不变，月度 2026-12 的退款率会“反转”。汇率变更见洞察 3：2027-01 实际 1,149,819.49 元，固定 9.1 为 1,091,202.93 元，差 +58,616.56 元（+5.37%）；月末 10.101 为 1,211,235.25 元，比实际高 61,415.76 元（+5.34%）。")
CAP("表 7　结论稳定性表（5 条洞察 × 3 个变更）")
T(["洞察","变更一：延展 TikTok","变更二：GBP 汇率","变更三：退款归订单月"], [
 ("I1 平台利润错位","减弱：延展贡献率 51.4%，高于原期 TikTok 50.1%，但仍低于 Shopee 53.2%；无同期对照、退货不完整","不变：汇率同比例作用于 GMV 与成本，平台排序不变","不变：退款差 1.76 万元，平台排序不变"),
 ("I2 延展份额是覆盖假象","加强：naive 33.5%→47.1%，同口径仍 33.5%","不变：汇率不改变覆盖范围","不变：退款口径不影响 GMV 份额"),
 ("I3 1 月增长靠汇率","加强：实际比固定 9.1 高 5.37%","加强：月末 10.101 比实际再高 5.34%","不变：退款口径不影响汇率折算"),
 ("I4 高广告没买来利润","减弱：延展广告占比 9.58%，高于原期 7.68%，但延展贡献率 51.4% 未下降；高广告组只在原期成立","不变：汇率同方向作用于广告与 GMV","不变：退款口径不改变广告占比"),
 ("I5 退款主因是物流/尺码","减弱：延展退货只到 2026-12，缺 2027-01/02","不变：汇率不影响退货原因","加强：订单月归属让退货与销售同月对齐"),
], [3.3,5.6,3.3,3.7], fs=7.8, align_left=True)
P("最重要的变化是 I1 从“加强”改为“减弱”。最初把延展期商品成本 1,342,312.22 元误读为贡献，得到 39.02% 的贡献率，看起来“规模扩张、利润更薄”；重算后贡献是 1,768,433.84 元、贡献率 51.40%，反而高于原期 TikTok 50.08%。这不是措辞问题，而是方向问题：如果不复核字段，会把一条“证据不足”写成“加强”，进而误导预算。修正记录见过程材料《06_AI纠错记录.csv》A3。")
Hh("（四）评分关注点自检与交付说明",2)
P("按封面评分表逐项自检，结果见表 8。需要承认的扣分风险：没有平台佣金与履约字段，贡献不等于净利润；库存只覆盖 40/60 个 SKU；延展期退货不完整；外部采集样本小；生命周期阈值是规则而非因果。这些限制没有用“行业经验”掩盖，而是在正文与图注中标注。")
CAP("表 8　评分关注点自检")
T(["评分项（分值）","本报告对应证据","自检结论"], [
 ("数据/文档预处理（15）","订单日汇率折算、退款归订单月、P005 合并、退货截断","10 项三方对账差异 0；P003 手算与看板一致"),
 ("规则/口径设计（15）","8 张口径卡 K1—K8；贡献、退款率、广告占比、库存周转定义","每张卡有备选、选择、量化影响；可追溯"),
 ("应用实现与调优（25）","单文件看板 4 类筛选联动、6 图 1 表、明细可查","本地双击可开；切片与明细一致"),
 ("评测与分析（20）","P003 手算、5 条洞察（含证伪条件）、3 条假设","计数误差 0；比率误差≤0.2pp；H2 被推翻如实保留"),
 ("报告结构与表达（15）","五段式结构、图表编号、口径统一","按模板顺序；多币种均写人民币口径"),
 ("创新性与业务价值（10）","加码/清仓量化、同款异码同一性判定、汇率压力测试","判断有量化依据；不靠“行业经验”"),
], [4.2,7.2,6.0], fs=7.9, align_left=True)
P("交付节点对应：S1 已提交 4 个指标手算工作簿、8 张口径卡 v1、平台采集记录、3 条假设、决策日志 v1；S2 已提交清洗后数据与规则说明、选品看板 v1、对账表、5 条洞察（含证伪条件）、假设检验表；S3 提交变更后 v2 看板、结论稳定性表、分析报告、一页纸摘要、演讲稿与 AI 使用/纠错记录。按用户最新要求，正式包不含演示视频，只保留演讲稿。禁止事项逐条对照：没有用最新汇率换算全期；退款没有计入退款月；同款异码先判定后合并；每条洞察都能指到切片；交付不是只有最终报告。")

# ================= 五、感想及体会 =================
Hh("五、感想及体会",1)
P("这次作业最大的感受是：数据能告诉你“卖了多少”，但不能自动告诉你“为什么涨、为什么跌”。一开始我也想把所有表拼成一张大表，用 GMV 排名直接给结论；真正做下去才发现，汇率时点、退款归属、同款异码、库存缺口，任何一个口径换掉，排名都会变。口径卡看起来是“形式”，其实是让结论能被别人复核的底线。")
P("第二个感受是“先怀疑，再下结论”。延展期份额从 33.5% 跳到 47.1%，很容易写成“TikTok 一家独大”；把 Amazon/Shopee 同期没有数据这件事拆出来，才发现是覆盖假象。2027-01 的 GMV 只降 3.38%，也是汇率把销量下降 6.48% 掩盖了。老师要求每条洞察写证伪条件，起初觉得麻烦，后来发现这是防止自欺的最有效办法。")
P("第三个感受是 AI 能加速，但不能代替核对。清洗、出图、写报告都可以让 AI 生成，可是字段误读、单位错位、图表标签重叠，还是得自己一行行看。这次把延展期商品成本误读成贡献，就是 AI 纠错记录里最值得保留的一条。以后再做分析，我会先写口径卡、先做手算基准，再让 AI 批量跑；结论可以大胆，证据必须能回到明细。")


# ================= 附录 =================
doc.add_page_break()
Hh("附录 A　八张口径卡",1)
P("完整字段（业务问题、备选、选择理由、量化影响、证据位置）见《05_过程材料/02_口径卡.csv》；下表保留决策与影响，便于答辩翻阅。")
T(["编号/主题","业务问题","本报告选择","量化影响/证据"], [
 ("K1 汇率时点","销售折算用下单日还是月末汇率？","逐笔订单日汇率；月末仅对照","GMV 13,386,304.25 vs 13,345,732.26，差 +40,571.99（+0.30%）"),
 ("K2 退款归属","退款算退款月还是原订单月？","原订单月；退货按 sale 截断","退款 466,586.70→484,228.50，差 +17,641.80；贡献率 +0.13pp"),
 ("K3 同款异码","P005 与 P005B 是否合并？","合并为 P005，销量/库存/广告归集","合并 GMV 275,788.79、贡献 90,585.93、3,162 件；避免双排名"),
 ("K4 在途库存","库存周转是否计入在途？","只用月末在手；在途单列","在手 5,557 件/413,307.12 元；含在途 8,182 件/608,742.81 元（+47.3%）"),
 ("K5 退款汇率","退款按订单日还是退款日汇率？","订单日汇率，与收入同口径","退款 484,228.50 vs 退款日 491,301.50，差 +7,073.00（+1.46%）"),
 ("K6 广告汇率","广告费按订单日还是月末汇率？","订单日汇率，与销售同口径","广告 828,318.03 vs 月末 825,623.68，差 +2,694.35（+0.33%）"),
 ("K7 时间窗口","延展 3 个月后份额能否直接比？","份额只用同口径 18 个月","TikTok 33.54% vs naive 21 个月 47.13%（+13.59pp）"),
 ("K8 原因归并","7 类退货原因如何归并？","归并为 5 类（质量/不喜欢各并 1 类）","质量 73（17.90%）；不喜欢 83 升第 2；物流 88 仍第 1"),
], [3.0,4.3,4.4,5.2], fs=7.6, align_left=True)
P("四类必答问题分别对应 K1 汇率时点、K2 退款归属、K3 同款异码、K4 在途库存；K5—K8 是本次数据特有的补充。每张卡都写“换了会差多少”，而不是只写“我选了哪个”。")

doc.add_page_break()
Hh("附录 B　过程材料与复现",1)
P("项目根目录按“学号_姓名_题目编号”组织；正式包不含演示视频，仅保留演讲稿。核心文件如下。")
T(["目录/文件","内容","用途"], [
 ("01_数据/原始数据","7 个官方 CSV","不改原始数据，保留可追溯源"),
 ("01_数据/清洗脚本/01_build.py","清洗、汇率、退货截断","一键生成清洗后数据"),
 ("01_数据/清洗后数据","sales/returns/inventory/products_clean","看板与指标的唯一输入"),
 ("02_分析/计算脚本","02_metrics.py、03_charts.py、04_hand_excel.py、05_cards.py、06_app.py、07_report.py","指标、图表、手算、口径卡、看板、报告"),
 ("02_分析/中间结果","20_metrics.json、10—14_*.csv、00_数据审计.json","所有报告数字的来源"),
 ("03_应用/跨境选品与生命周期看板.html","单文件离线看板","双击打开，4 类筛选 + 6 图 1 表"),
 ("04_报告","分析报告 docx/pdf、一页纸摘要、图表","提交版"),
 ("05_过程材料","手算工作簿、口径卡、采集、假设、对账、AI 纠错","过程留痕"),
 ("06_演示","演讲稿","4 分 30 秒—5 分钟逐字稿与时间提示"),
], [5.3,7.2,3.4], fs=8.1, align_left=True)
P("复现顺序：① 把 7 个官方 CSV 放入 01_数据/原始数据；② 运行 01_build.py，生成清洗后数据与审计 JSON；③ 运行 02_metrics.py，生成 20_metrics.json 与 10—14 表；④ 运行 03_charts.py、04_hand_excel.py、05_cards.py、06_app.py；⑤ 运行 07_report.py，用 LibreOffice 转 PDF。所有脚本用相对路径，不依赖本机绝对路径。")
PIC("代码节选_清洗脚本.png",14.5)
CAP("附图　清洗脚本关键段（节选；注释与右下角含“202471019 彭文茜”标识）",keep=False)
P("GitHub 仓库：https://github.com/yingjiangkaifeiji/ecom-selection-lifecycle-202471019（公开仓库，含代码、清洗数据与报告；不覆盖 202471017 的仓库）。")

doc.add_page_break()
Hh("附录 C　AI 纠错记录",1)
P("只记录会改变结论或影响可复现性的错误；措辞润色不列入。完整 5 条见《05_过程材料/06_AI纠错记录.csv》。")
T(["序号","AI 原文/错误","修正","依据"], [
 ("A1","三种币种直接相加再算平台份额","逐笔按订单日汇率折 CNY 再汇总","USD/SGD/GBP 量纲不同；修正后 Amazon 33.37%、Shopee 33.09%、TikTok 33.54%"),
 ("A2","用月末汇率折算全期销售","主口径改订单日，月末仅对照","月末 GMV 13,345,732.26，比订单日低 40,571.99；与 P003 手算 41,359.75 对不上"),
 ("A3","把延展期商品成本 1,342,312.22 误读为贡献，写成贡献率 39.02%","重算贡献 1,768,433.84、贡献率 51.40%；稳定性 I1 由“加强”改“减弱”","成本与贡献字段错位会把 51.4% 误写成 39.0%，足以反转结论方向"),
 ("A4","库存金额写成 1,092,055 元“唯一口径”","只用 40 个有快照 SKU 的月末在手×成本；在途单列","1,092,055 无法从任何一张表复算；413,307.12 可由 inventory_clean 复算"),
 ("A5","平台图配色按排序位置赋值，TikTok 被画成蓝色","按平台名显式映射颜色并重出图","颜色错配会让读者把 TikTok 误认成 Amazon；重出后 TikTok 暖棕、Amazon 蓝、Shopee 绿"),
], [1.2,4.8,5.0,5.5], fs=7.4, align_left=True)
Hh("附录 D　答辩速查",2)
P("Q1 为什么用订单日汇率？ 答：成交发生在下单日，订单日汇率把经营与汇率波动分开；月末口径差 0.30%，只作对照。")
P("Q2 为什么退款归原订单月？ 答：收入与退款同月对齐；按退款月会漏掉 2026-12 的 17,641.80 元回填，月度退款率会反转。")
P("Q3 为什么 P005B 并到 P005？ 答：名称、成本 47.77、标准售价 86.09、品类四项一致；合并后 GMV 275,788.79 元、贡献 90,585.93 元。")
P("Q4 5 条洞察哪条最容易被推翻？ 答：I1 平台利润错位；延展期贡献率 51.40% 高于原期 TikTok 50.08%，但仍低于 Shopee 53.21%，且无同期对照，只能算证据减弱。")
P("Q5 为什么正式包没有视频？ 答：按用户最新要求，06_演示只保留演讲稿；视频不作为正式交付物。")


doc.save(OUT)
print("saved",OUT)
