# -*- coding: utf-8 -*-
import os, json, sys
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
def P(text="",size=10.5,bold=False,align=None,indent=True,after=0,line=1.35,font=BODY,keep=False,color=None):
    p=doc.add_paragraph(); pf=p.paragraph_format
    pf.space_before=Pt(2); pf.space_after=Pt(after); pf.line_spacing=line; pf.keep_with_next=keep
    if indent: pf.first_line_indent=Pt(size*2)
    if align is not None: p.alignment=align
    if text:
        parts=str(text).split("**")
        for i,part in enumerate(parts):
            if part:
                r=p.add_run(part); style_run(r,font,size,(bold or i%2==1),color)
    return p
def style_run(r,font,size,bold=False,color=None):
    r.font.name=font; r.font.size=Pt(size); r.bold=bold
    if color: r.font.color.rgb=RGBColor(*color)
    r._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"),font)
def Hh(text,level=1):
    p=doc.add_paragraph(); p.style=doc.styles["Heading %d"%level]; pf=p.paragraph_format
    pf.space_before=Pt(10 if level==1 else 6); pf.space_after=Pt(5 if level==1 else 3)
    pf.line_spacing=1.25; pf.first_line_indent=Pt(0); pf.keep_with_next=True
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
def footer_page(section):
    p=section.footer.paragraphs[0]; p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    r=p.add_run(); fld=OxmlElement("w:fldSimple"); fld.set(qn("w:instr"),"PAGE"); r._r.append(fld); style_run(r,BODY,9)

doc=Document()
sec=doc.sections[0]
sec.page_width,sec.page_height=Cm(21),Cm(29.7)
sec.top_margin=sec.bottom_margin=Cm(2.2); sec.left_margin=sec.right_margin=Cm(2.5)
sec.header_distance=Cm(1.1); sec.footer_distance=Cm(1.0)
sec.different_first_page_header_footer=True
footer_page(sec)
# 默认样式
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
# 总分列纵向合并
t.cell(0,3).merge(t.cell(6,3))
# 备注行：前格“备注”，后三格合并
m=t.rows[7].cells[0].merge(t.rows[7].cells[3]); m.text=""
pp=m.paragraphs[0]; pp.alignment=WD_ALIGN_PARAGRAPH.LEFT
style_run(pp.add_run("备注："),BODY,9.2,True)
style_run(pp.add_run("如有大段抄袭或雷同文章均为不合格"),BODY,8.8)
for row in t.rows[:7]:
    row.height=Cm(0.68)
t.rows[7].height=Cm(0.72)
p=doc.add_paragraph(); p.paragraph_format.space_before=Pt(4); p.paragraph_format.line_spacing=1.0
style_run(p.add_run("注：评分标准和各项标准满分仅供教师参考"),BODY,9)
doc.add_page_break()

# ================= 目录 =================
p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_before=Pt(2); p.paragraph_format.space_after=Pt(10)
style_run(p.add_run("目　　录"),HEAD,20,True)
entries=[(1,"一、背景与目标"),(2,"（一）业务问题"),(2,"（二）数据与交付边界"),
 (1,"二、数据与方法"),(2,"（一）数据体检与清洗"),(2,"（二）手算基准与八张口径卡"),(2,"（三）评分卡与生命周期"),
 (1,"三、口径决策与对账"),(2,"（一）八张口径卡的选择"),(2,"（二）手算、看板、报告三方对账"),
 (1,"四、选品结果与生命周期"),(2,"（一）平台与品类：规模与利润错位"),(2,"（二）SKU 分层与处置动作"),
 (1,"五、五条洞察与建议"),(2,"（一）洞察 1—3"),(2,"（二）洞察 4—5"),
 (1,"六、变更响应与结论稳定性"),(2,"（一）延展期、汇率与退款归属"),(2,"（二）结论稳定性表"),
 (1,"七、局限与后续"),(1,"附录 A　八张口径卡"),(1,"附录 B　过程材料与复现"),(1,"附录 C　AI 纠错记录"),(1,"附录 D　答辩速查")]
toc={}
if os.path.exists(TOCF):
    toc={x["title"]:x["page"] for x in json.load(open(TOCF,encoding="utf-8"))}
for lv,txt in entries:
    q=doc.add_paragraph(); pf=q.paragraph_format
    pf.space_before=Pt(1); pf.space_after=Pt(1); pf.line_spacing=1.05
    pf.left_indent=Cm(0 if lv==1 else 0.8)
    pf.tab_stops.add_tab_stop(Cm(15.5),WD_TAB_ALIGNMENT.RIGHT,WD_TAB_LEADER.DOTS)
    style_run(q.add_run(txt),HEAD if lv==1 else BODY,10.5,lv==1)
    style_run(q.add_run("\t"+str(toc.get(txt,""))),BODY,10.5)
doc.add_page_break()

# ================= 一、背景 =================
Hh("一、背景与目标",1)
Hh("（一）业务问题",2)
P("澜途出海在 Amazon-US、Shopee-SG、TikTokShop-UK 三个平台销售家居、户外、健身、厨房、宠物五类商品，以 USD、SGD、GBP 本地币种结算。管理层看到的报表是“销售额在涨、利润没跟上”：同一款商品在不同平台有不同编码，退货又常在下单后一两个月才发生；按当天汇率把所有金额拼成一张人民币报表，规模排名和利润排名经常对不上。")
P("本次分析要回答三个问题：第一，哪些商品值得继续加码、哪些应该清仓；第二，有限的广告预算应该投向哪个平台和品类；第三，当汇率、退款归属和增量数据同时变化时，原来的选品结论还站不站得住。三个问题对应三条交付主线：一套可复核的口径、一个可交互的看板、五条能被证伪的经营洞察。")
Hh("（二）数据与交付边界",2)
P("数据全部来自课程发放包，不使用自造模拟数据。原始表 5 张、增量表 2 张，覆盖 2025-06—2026-11 共 18 个月，TikTokShop-UK 另延展至 2027-02。基础期 5,772 行销售、402 行退货、720 行库存快照、2,097 行汇率；延展期 953 行销售、270 行汇率。销售表有 60 个唯一商品（P005 与 P005B 为同款异码），库存只覆盖 P001—P040 共 40 个 SKU。")
P("边界需要先说清楚：发放包没有平台佣金、履约费、流量与加购表，也没有评分字段。因此本报告的“贡献”是净 GMV 减商品成本、再减广告费后的贡献毛利，不是净利润；库存周转只用月末在手，不含在途；外部采集只用于形成假设，不替代内部数据。所有估算字段在数据字典与口径卡中标注，不用“行业经验”填补缺失值。")

Hh("二、数据与方法",1)
Hh("（一）数据体检与清洗",2)
P("先做四项体检：主键是否唯一、字段是否完整、口径是否一致、时间是否覆盖。体检没有发现销售主键重复，但发现了同款异码、退货超量、零销量、广告大于销售额、库存缺口五类问题。处理原则是“能回联的回联、能截断的截断、不能补的明确标注”，不为了让报表好看而删除异常。")
CAP("表 1　原始数据规模与体检结果")
T(["数据表/检查项","规模或数量","关键发现","处理"], [
 ("sales_daily","5,772 行；2025-06—2026-11","sale_id 唯一；3 行销量为 0；142 行广告费>销售额（2.46%）","保留并标记；异常广告作为低效投放信号"),
 ("returns","402 行；390 个 sale_id","11 个 sale_id 有多条退货；11 个 sale_id 退货件数>销量，超量 53 件","按 sale 截断：2,859→2,806 件；退款 491,184.15→484,228.50 元"),
 ("products","61 行；60 个唯一商品","P005 与 P005B 名称、成本 47.77、标准售价 86.09 完全一致","P005B 并入 P005，按 GMV 归集"),
 ("inventory","720 行；18 个月","仅 P001—P040 共 40 个 SKU 有快照","只用有快照 SKU；缺失 20 个标注“未提供”"),
 ("fx_rates","2,097 行；逐日","销售行无汇率缺失","订单日汇率为主口径；月末汇率做对照"),
 ("增量表","953 行销售 + 270 行汇率","仅 TikTokShop-UK；2026-12—2027-02","单独标记 is_ext，不混入同口径平台比较"),
], [2.8,4.1,5.0,4.0], fs=8.2, align_left=True)
P("清洗脚本按固定顺序执行：解析日期与月份；P005B→P005；销售按 sale_id 去重；订单日汇率与月末汇率双列折算；计算 gmv_cny、ad_cny、cogs_cny；退货按 sale 汇总并截断；输出清洗后数据与审计 JSON。脚本不写死绝对路径，换同结构数据只需改输入目录。")
P("退货原因原值有 7 类，其中“质量/质量问题”“七天无理由/不喜欢”是同一语义的两种写法，归并为 5 类。归并后物流损坏 88 件（24.14%）、不喜欢 83 件（21.41%）、重复下单 82 件（19.43%）、质量 73 件（17.90%）、尺码 76 件（17.13%）。这一步会改变第二名与第三名的顺序：不归并时“不喜欢”82 件与“重复下单”82 件并列，归并后“不喜欢”83 件单独第二。")

Hh("（二）手算基准与八张口径卡",2)
P("手算切片选 P003 / Amazon-US / 2025-09：9 笔销售、149 件，本地销售额 USD 5,731.31。逐笔按订单日汇率折算，GMV 41,359.75 元；广告费 USD 602.52，折 4,351.35 元，广告占比 10.52%。两笔退货发生在 10 月，按原订单月回填：S005765 退 2 件、USD 82.34；S005768 退 1 件、USD 36.36；合计 3 件、USD 118.70、862.83 元，件数退款率 2.013%、金额退款率 2.086%。若用 2025-09 月末汇率，GMV 为 41,477.49 元，比订单日口径高 117.74 元，只作敏感性对照。")
CAP("表 2　P003 / Amazon-US / 2025-09 逐笔手算（金额单位：USD / CNY）")
rows=[]
for i,x in enumerate(H["rows"]):
    rows.append((i+1,x["sale_id"],x["date"],x["units"],F(x["unit_price_local"],2),F(x["revenue_local"],2),F(x["rate"],4),F(x["gmv_cny"],2),F(x["ad_cny"],2)))
rows.append(("合计","—","—",H["units"],"—",F(H["revenue_local"],2),"—",F(H["gmv_cny"],2),F(H["ad_cny"],2)))
T(["#","销售单号","日期","件数","单价","销售额","汇率","GMV","广告费"],rows,[0.8,1.9,1.9,0.9,1.5,1.9,1.4,2.1,1.9],fs=7.6)
P("四个指标的计算式写在表下：GMV=Σ(销售额×订单日汇率)=41,359.75；广告占比=Σ广告费(CNY)÷GMV=4,351.35÷41,359.75=10.52%；退款率(件数)=3÷149=2.013%；退款率(金额)=862.83÷41,359.75=2.086%。完整公式、退货明细与复核说明在《01_手算工作簿.xlsx》，PDF 为锁定版。")
P("由这次手算出发，定下 8 张口径卡，覆盖汇率时点、退款归属、同款异码、在途库存四类必答问题，另加退款金额汇率、广告汇率、时间窗口、退货原因归并四张。每张卡都写备选、选择、影响方向与可复算的幅度，完整表见附录 A，正文只挑影响最大的三张说明：")
P("第一，汇率时点。订单日口径 GMV 13,386,304.25 元，月末口径 13,345,732.26 元，差 40,571.99 元（0.30%）。差异不大，但方向是“月末低估”，因为 2025-06—2026-11 人民币对三个币种整体偏强；如果拿月末汇率做月度考核，会把汇率波动误判成经营下滑。")
P("第二，退款归属。按退款月统计（截至 2026-11）退款 466,586.70 元，按订单月回填 484,228.50 元，差 17,641.80 元，全部来自 2026-12 的退货回到原销售月。月度层面，2026-12 的退款率会从 1.76 万“消失”，2026-10 等月份被抬高；年度层面贡献率只差 0.13 个百分点，但月度经营会误判。")
P("第三，同款异码。P005 与 P005B 合并后 GMV 275,788.79 元、贡献 90,585.93 元、3,162 件。如果不合并，两个码分别排名，都进不了加推前列，库存与评分还会重复展示；合并后只算一次，代价是 P005B 的独立 listing 表现被平均掉，需要在商品档案中保留原始编码映射。")

Hh("（三）评分卡与生命周期",2)
P("评分卡用五个维度：需求热度 25%（近 6 个月 GMV 分位）、增长 20%（近 6 个月斜率）、盈利 25%（近 6 个月净贡献率）、退款 15%（退款率逆序）、库存 15%（周转与覆盖；无快照记 0 分并标注）。每个维度先转百分位，加权得到 0—100 分。权重不是统计最优，200 次扰动下 Top10 平均重合 7.84 个、最低 4 个，所以对外只报档位，不报“第几名”。")
P("两道护栏防止分数误杀：净贡献率低于 15% 或库存不健康的，不得“加推”；GMV 份额不低于 1.5% 的，不直接“淘汰”，最多降为“观察”。生命周期用近 6 个月规则：上市≤6 个月为导入；斜率>0.08 为成长；<−0.08 为衰退；近 3 月均销低于中位数为长尾；其余为成熟。本次数据没有近 6 个月新上架，导入期为 0。")

Hh("三、口径决策与对账",1)
Hh("（一）八张口径卡的选择",2)
P("八张卡的核心不是“选哪个”，而是“换了以后差多少、会不会改结论”。表 3 是摘要，完整备选与证据位置见附录 A 与《02_口径卡.csv》。")
CAP("表 3　八张口径卡摘要（完整版见附录 A）")
T(["编号/主题","本报告选择","量化影响（基础期或指定切片）"], [
 ("K1 汇率时点","订单日汇率；月末仅对照","GMV 13,386,304.25 vs 13,345,732.26，差 +40,571.99（+0.30%）"),
 ("K2 退款归属","原订单月；退货按 sale 截断","退款 466,586.70→484,228.50，差 +17,641.80；贡献率 +0.13pp"),
 ("K3 同款异码","P005B→P005 合并","合并 GMV 275,788.79、贡献 90,585.93、3,162 件"),
 ("K4 在途库存","只用月末在手；在途单列","在手 5,557 件/413,307.12 元；含在途 8,182 件/608,742.81 元（+47.3%）"),
 ("K5 退款汇率","订单日汇率，与收入同口径","退款 484,228.50 vs 退款日 491,301.50，差 +7,073.00（+1.46%）"),
 ("K6 广告汇率","订单日汇率，与销售同口径","广告 828,318.03 vs 月末 825,623.68，差 +2,694.35（+0.33%）"),
 ("K7 时间窗口","份额只用同口径 18 个月","TikTok 份额 33.54% vs naive 21 个月 47.13%（+13.59pp）"),
 ("K8 原因归并","7 类归并为 5 类","质量 73（17.90%）；不喜欢 83 升第 2；物流 88 仍第 1"),
], [3.2,6.2,6.5], fs=8.2, align_left=True)

Hh("（二）手算、看板、报告三方对账",2)
P("对账不是“数字看起来一样”，而是同一口径下逐项比。手算工作簿、看板 2025-09/P003/Amazon-US 切片、报告表 2 三方对齐，10 个核对点差异全部为 0；比率保留三位小数，差异 0.000 个百分点。")
CAP("表 4　P003 / Amazon-US / 2025-09 三方对账")
T(["指标","手算","看板","报告","差异"], [
 ("GMV（CNY）","41,359.75","41,359.75","41,359.75","0.00"),
 ("本地销售额（USD）","5,731.31","5,731.31","5,731.31","0.00"),
 ("广告费（CNY）","4,351.35","4,351.35","4,351.35","0.00"),
 ("广告占比","10.52%","10.52%","10.52%","0.00pp"),
 ("退款件数","3","3","3","0"),
 ("退款金额（CNY）","862.83","862.83","862.83","0.00"),
 ("退款率（件数）","2.013%","2.013%","2.013%","0.000pp"),
 ("退款率（金额）","2.086%","2.086%","2.086%","0.000pp"),
 ("销量（件）","149","149","149","0"),
 ("销售行数","9","9","9","0"),
], [4.2,2.8,2.8,2.8,3.3], fs=8.5)
P("差异定位到销售行：9 笔销售单号为 S005764—S005772；退货为 S005765 的 2 件与 S005768 的 1 件。看板中选“2025-09（手算切片）”、平台 Amazon-US、品类户外露营，明细表可看到 P003 的 9 行；报告表 2 与工作簿逐行一致。")
P("需要说明一处“看似不一致”：看板默认展示 18 个月汇总，P003/Amazon-US 的 GMV 是 45.9 万元，不是 41,359.75 元；切到 2025-09 才是手算切片。这不是数据错，而是时间筛选口径不同。任何对外引用都必须带时间窗，否则会被误读。")

Hh("四、选品结果与生命周期",1)
Hh("（一）平台与品类：规模与利润错位",2)
P("先看平台。三个平台的 GMV 几乎三分天下，但利润差距明显：TikTok 规模第一、贡献率最低；Shopee 规模第三、贡献率最高；Amazon 居中。")
CAP("表 5　三平台核心指标（基础期 2025-06—2026-11，订单日汇率，退款归订单月）")
rows=[]
for r in plat.itertuples():
    rows.append((r.platform,F(r.gmv/1e4,1),F(r.share*100,2)+"%",F(r.gmv and r.refund/r.gmv*100,2)+"%",F(r.ad_rate*100,2)+"%",F(r.margin*100,2)+"%",F(r.gmv/r.units,0)))
rows.append(("合计",F(D["kpi_base"]["gmv"]/1e4,1),"100.00%",F(D["kpi_base"]["refund_rate"]*100,2)+"%",F(D["kpi_base"]["ad_rate"]*100,2)+"%",F(D["kpi_base"]["margin"]*100,2)+"%",F(D["kpi_base"]["gmv"]/D["kpi_base"]["units"],0)))
T(["平台","GMV（万元）","份额","退款率","广告占比","净贡献率","件均价（元）"],rows,[3.5,2.8,2.2,2.2,2.3,2.3,2.6],fs=8.5)
P("TikTok 的 GMV 4,489,708.22 元、占 33.54%，净贡献率 50.08%，比 Shopee 的 53.21% 低 3.13 个百分点；广告占比 7.68%，是三个平台最高；退款率 3.94%，也是最高。Amazon 的 GMV 4,467,106.70 元、占 33.37%，贡献率 51.68%，广告 6.17%、退款 3.65%，处在中间。Shopee 的 GMV 最低（4,429,489.33 元，33.09%），但贡献率最高、广告最低（4.69%）、退款率最低（3.26%）。")
P("差距不是“TikTok 投得多所以不赚钱”这么简单：TikTok 的广告占比只比 Shopee 高 2.99 个百分点，贡献率却低 3.13 个百分点；退款率高 0.69 个百分点，能解释一部分，但不足以解释全部。更合理的假设是平台成本结构与商品组合共同作用，而发放包没有佣金与履约字段，无法把差额拆干净。这一点必须写进局限，不能用“平台抽成高”一句话糊过去。")
CAP("表 6　五品类核心指标（基础期）")
rows=[]
for r in cat.sort_values("gmv",ascending=False).itertuples():
    rows.append((r.category,F(r.gmv/1e4,1),F(r.share*100,2)+"%",F(r.margin*100,2)+"%",F(r.refund_rate*100,2)+"%",F(r.ad_rate*100,2)+"%"))
T(["品类","GMV（万元）","份额","净贡献率","退款率","广告占比"],rows,[3.5,2.8,2.4,2.6,2.4,2.6],fs=8.5)
P("品类层面，户外露营 GMV 304.1 万元、占 22.72%，贡献率 52.55%，是“规模与利润都靠前”的第一梯队；健身 292.3 万元、51.08%；家居 278.5 万元、51.57%；厨房 240.2 万元、52.18%；宠物 223.6 万元、50.73%。五个品类的贡献率只差 1.82 个百分点，说明品类不是利润差异的主因，平台与 SKU 层才是。")
PIC("图2_平台GMV与贡献率.png",13.8)
CAP("图 2　三平台 GMV 与净贡献率（基础期 18 个月）",keep=False)
PIC("图3_品类GMV与贡献率.png",13.8)
CAP("图 3　五品类 GMV 与净贡献率（基础期 18 个月）",keep=False)

Hh("（二）SKU 分层与处置动作",2)
P("180 个 SKU-平台行按近 6 个月规则分层：成长 65、衰退 62、长尾 29、成熟 24，导入 0。动作按评分卡与护栏给出：加推 13、维持 56、观察 53、淘汰 58。加推的 13 行合计 GMV 149.4 万元、贡献 91.3 万元，分别占全盘的 11.16% 与 13.70%，不是把资源全压给少数爆款，而是把“自然贡献率高、广告依赖低”的一批挑出来。")
CAP("表 7　生命周期与动作分布")
rows=[]
for lc in ["成长","衰退","长尾","成熟"]:
    g=sku[sku.lifecycle==lc]; rows.append((lc,len(g),F(g.gmv.sum()/1e4,1),F(g.gmv.sum()/sku.gmv.sum()*100,2)+"%",F(g.contrib.sum()/1e4,1)))
T(["生命周期","SKU-平台数","GMV（万元）","GMV 占比","贡献（万元）"],rows,[3.4,2.8,3.2,3.0,3.4],fs=8.7)
P("成长型数量最多（65 个），GMV 473.9 万元、贡献 237.1 万元；衰退型 62 个，GMV 463.4 万元、贡献 228.3 万元，规模与成长型几乎一样，说明“衰退”不等于“没价值”，更多是增长斜率转负，处置上应“维持+观察”，而不是一刀切淘汰。长尾 29 个只有 142.9 万元 GMV、61.1 万元贡献，是清仓的主要来源；成熟 24 个 GMV 258.4 万元、贡献 139.9 万元，是稳定现金流。")
CAP("表 8　加推名单（13 个 SKU-平台，按评分降序）")
rows=[]
for r in sku[sku.action=="加推"].sort_values("score",ascending=False).itertuples():
    rows.append((r.pid,r.platform,r.category,r.lifecycle,F(r.gmv6/1e4,1),F(r.margin6*100,1)+"%",F(r.ad_rate6*100,1)+"%",F(r.score,1)))
T(["SKU","平台","品类","生命周期","近6月GMV(万)","贡献率","广告占比","评分"],rows,[1.5,2.7,2.2,1.7,2.5,1.9,1.9,1.7],fs=7.8)
P("这份名单有两个特征：第一，Shopee 占 7 个（P019、P031、P059、P034、P002、P021、P004），TikTok 占 4 个（P046、P053、P002、P054），Amazon 只有 1 个（P046）；第二，13 个里 11 个是成长型，2 个是成熟型（P002/TikTok、P054/TikTok），没有衰退型或长尾型。这不是说 Amazon 没有好商品，而是 Amazon 的高贡献 SKU 大多已经在“维持”档，加推的边际空间不如 Shopee/TikTok。")
P("淘汰 58 个，合计 GMV 302.6 万元（22.60%）、贡献 127.3 万元（19.10%）。淘汰不是“清掉所有低分”，而是清掉“分数低、库存有压力、贡献有限”的长尾；其中有库存快照的 SKU 释放的库存金额约 8.4 万元，具体清单见 13_SKU平台评分.csv。观察 53 个、维持 56 个，分别对应“再给一个窗口”和“守住基本盘”。")
PIC("图4_生命周期分布.png",12.8)
CAP("图 4　生命周期分布与组内 GMV（基础期近 6 个月规则）",keep=False)
PIC("图5_广告强度与贡献率.png",13.8)
CAP("图 5　广告占比与净贡献率散点（180 个 SKU-平台，近 6 个月）",keep=False)

Hh("五、五条洞察与建议",1)
Hh("（一）洞察 1—3",2)
P("**洞察 1｜平台利润错位：TikTok 规模第一，贡献率垫底。** 现象：TikTok GMV 占 33.54%，贡献率 50.08%，比 Shopee 低 3.13 个百分点；广告占比 7.68%、退款率 3.94%，都是三平台最高。证据：表 5；TikTok 贡献 215.99 万元，Shopee 228.02 万元，Amazon 222.45 万元。原因假设：TikTok 的内容流量更依赖付费投放，退货/履约摩擦更高；但发放包没有佣金与履约字段，不能把差额全部归因于平台抽成。行动：TikTok 广告占比上限设 7%，预算向 Shopee 的成长型 SKU 倾斜；TikTok 先修退货与履约，再谈扩量。预期影响：按 TikTok 基础期 GMV 4,489,708 元，广告占比每降 1 个百分点约释放 4.49 万元贡献（未计 GMV 下滑）。证伪条件：若 TikTok 广告占比压到 6% 后贡献率仍低于 Shopee 3 个百分点，或补齐同期退货后 TikTok 贡献率反超 Shopee，则“规模第一、利润垫底”不成立。")
P("**洞察 2｜延展后的份额跳升是覆盖假象。** 现象：并入 2026-12—2027-02 后，TikTok 的 naive 份额从 33.54% 跳到 47.13%，看起来“一家独大”。证据：新增 3 个月只有 TikTokShop-UK 有数据，Amazon/Shopee 为 0；全期 GMV 16,826,764.01 元，其中延展期 3,440,459.75 元全部来自 TikTok。原因假设：不是 TikTok 抢了份额，而是数据覆盖不对称。行动：对外汇报只写“同口径 18 个月份额”；若要比较 21 个月，必须补齐另两平台同期数据。预期影响：避免把 13.59 个百分点的“假跳升”写进预算，按同口径分配资源。证伪条件：若补齐 Amazon/Shopee 2026-12—2027-02 数据后，TikTok 份额仍高于 40%，则不是覆盖假象。")
P("**洞察 3｜2027-01 的增长主要来自 GBP 升值。** 现象：2027-01 TikTok GMV 1,149,819.49 元，环比 2026-12 的 1,190,019.65 元只降 3.38%；但销量从 6,541 降到 6,117，降 6.48%。证据：按月初固定 9.1 折算，GMV 1,091,202.93 元，汇率贡献 +58,616.56 元（+5.37%）；按下单日加权汇率 9.5888 与实际一致；按月末 10.101 折算则高 61,415.76 元（+5.34%）。原因假设：GBP 在 2027-01 单月升值超过 8%，把销量下滑“翻译”成了 GMV 基本持平。行动：TikTok 英国站报价与预算按汇率情景做 ±8% 压力测试；财务统一用下单日汇率做经营考核，月末汇率只做报表折算。预期影响：若汇率回吐 5%，同销量下 GMV 会少约 5.7 万元/月。证伪条件：若 2027-01 销量环比为正、且汇率贡献小于 2%，则“汇率驱动”不成立。")

Hh("（二）洞察 4—5",2)
P("**洞察 4｜高广告强度没有买来利润。** 现象：近 6 个月广告占比>12% 的 SKU-平台有 35 个，只占 6 个月 GMV 的 8.51%，贡献率中位数 36.67%，明显低于全体的 49.11%；这组广告占比中位数 16.53%。证据：13_SKU平台评分.csv 的 ad_rate6 与 margin6；图 5 右上区域点少、右下区域点多。原因假设：高广告组大多是“靠投放续命”的成熟/衰退品，自然转化不足；也可能是新品冷启动，但本次没有导入期 SKU，排除新品解释。行动：把“广告占比>12% 且贡献率<40%”列入停投/降预算清单；加推只给自然贡献率≥50%、广告占比≤7% 的 SKU。预期影响：35 个高广告行若广告占比从 16.53% 压到 12%，按 6 个月 GMV 385,427.59 元估算可释放约 1.9 万元贡献（未计 GMV 损失）。证伪条件：若高广告组在后续 2 个月贡献率回升到 45% 以上，或降预算后 GMV 下滑超过广告节省，则“买量无效”被推翻。")
P("**洞察 5｜退款主因是物流与尺码，不是质量。** 现象：截断后退款件数中，物流损坏 677.3 件（24.14%）、不喜欢 600.6 件（21.41%）、重复下单 545.1 件（19.43%）、质量 502.1 件（17.90%）、尺码 480.8 件（17.13%）；物流+尺码 41.27%，质量不到 18%。证据：14_退款原因.csv；两笔手算退货也分别是“不喜欢”和“质量”，但样本太小，不能反推总体。原因假设：户外/家居大件的包装与尺寸信息不足，导致运输损坏和尺码不符；质量不是首要矛盾。行动：户外/家居大件改加强包装、补尺寸图与实拍；尺码类补尺码表；质量抽检保持常规，不因“质量”一词就加严全检。预期影响：物流+尺码各降 5 个百分点，按 484,228.50 元退款额估算，可减少约 4.8 万元退款。证伪条件：若按原因拆分后质量类退款金额占比>30%，或物流/尺码整改后退款率不降，则结论不成立。")

Hh("六、变更响应与结论稳定性",1)
Hh("（一）延展期、汇率与退款归属",2)
P("变更单有三项：补充 TikTokShop-UK 2026-12—2027-02 数据；GBP 单月波动超过 8%；退款归属由退款月改为订单月。三项都重跑，不覆盖 v1，而是生成 v2 对照。")
P("延展期 953 行、18,330 件、GMV 3,440,459.75 元；广告 329,713.69 元、商品成本 1,342,312.22 元，贡献 1,768,433.84 元、贡献率 51.40%，广告占比 9.58%。月度 GMV 分别为 119.00 万元、114.98 万元、110.06 万元，贡献率 50.85%、52.16%、51.20%。延展期贡献率高于原期 TikTok 的 50.08%，但仍低于 Shopee 原期的 53.21%；由于没有同期 Shopee/Amazon 对照、退货只到 2026-12，不能据此说“规模扩张稀释利润”，也不能说“TikTok 利润改善”，只能算证据减弱。")
P("全期（21 个月）GMV 16,826,764.01 元、净 GMV 16,342,535.51 元、贡献 8,432,979.90 元、贡献率 51.60%、广告占比 6.88%。退款率 2.88% 是低估：延展期只有 2026-12 的退货，2027-01/02 的退货尚未发生或未接入，不能与 18 个月口径直接比。")
P("汇率变更见洞察 3：2027-01 实际 1,149,819.49 元，固定 9.1 为 1,091,202.93 元，差 +58,616.56 元（+5.37%）；月末 10.101 为 1,211,235.25 元，比实际高 61,415.76 元（+5.34%）。退款归属变更见口径卡 K2：退款 466,586.70→484,228.50 元，差 17,641.80 元；分平台 Amazon +8,398.96、Shopee +6,439.15、TikTok +2,803.69，平台排序不变，月度 2026-12 的退款率会“反转”。")
PIC("图6_延展份额与汇率.png",15.0)
CAP("图 6　延展期份额假象与 2027-01 汇率情景（左：平台份额；右：TikTok 1 月 GMV）",keep=False)

Hh("（二）结论稳定性表",2)
P("稳定性表覆盖 5 条洞察 × 3 个变更，共 15 格。判断标准：新证据让结论更强叫“加强”，让结论更弱但仍成立叫“减弱”，方向相反叫“反转”，无影响叫“不变”。")
CAP("表 9　结论稳定性表（变更后）")
T(["洞察","变更一：延展 TikTok","变更二：GBP 汇率","变更三：退款归订单月"], [
 ("I1 平台利润错位","减弱：延展贡献率 51.4%，高于原期 TikTok 50.1%，但仍低于 Shopee 53.2%；无同期对照、退货不完整，规模稀释利润证据不足","不变：汇率同比例作用于 GMV 与成本，平台排序不变","不变：退款差 1.76 万元，平台排序不变"),
 ("I2 延展份额是覆盖假象","加强：naive 33.5%→47.1%，同口径仍 33.5%","不变：汇率不改变覆盖范围","不变：退款口径不影响 GMV 份额"),
 ("I3 1 月增长靠汇率","加强：实际比固定 9.1 高 5.37%","加强：月末 10.101 比实际再高 5.34%","不变：退款口径不影响汇率折算"),
 ("I4 高广告没买来利润","减弱：延展广告占比 9.58%，高于原期 7.68%，但延展贡献率 51.4% 未下降；高广告组只在原期成立","不变：汇率同方向作用于广告与 GMV","不变：退款口径不改变广告占比"),
 ("I5 退款主因是物流/尺码","减弱：延展退货只到 2026-12，缺 2027-01/02","不变：汇率不影响退货原因","加强：订单月归属让退货与销售同月对齐"),
], [3.3,5.6,3.3,3.7], fs=7.8, align_left=True)
P("最重要的变化是 I1 从“加强”改为“减弱”。最初把延展期商品成本 1,342,312.22 元误读为贡献，得到 39.02% 的贡献率，看起来“规模扩张、利润更薄”；重算后贡献是 1,768,433.84 元、贡献率 51.40%，反而高于原期 TikTok 50.08%。这不是措辞问题，而是方向问题：如果不复核字段，会把一条“证据不足”写成“加强”，进而误导预算。修正记录见附录 C 的 A3。")

Hh("七、局限与后续",1)
P("第一，贡献不是净利润。发放包没有平台佣金、履约费、支付手续费，本报告只扣商品成本与广告；平台之间的真实利润差可能被低估或高估。后续若能拿到佣金率与履约单价，应在 SKU-平台层重算，而不是用一个统一比例拍脑袋。")
P("第二，库存只覆盖 40/60 个 SKU。P041—P060 与 P005B 没有月末快照，这 20 个 SKU 占近 6 个月 GMV 的 31.43%。本报告不估算、不插值，库存健康分记 0 并标注“缺失”；这会让部分高 GMV SKU 的评分偏低，加推名单可能漏掉它们。后续应补齐库存快照，或至少提供在途与入库计划。")
P("第三，延展期退货不完整。2026-12—2027-02 只有 2026-12 的退货，退款率 2.88% 是低估；延展期贡献率 51.40% 未扣未来退货，真实值会更低。对外引用必须注明“退货截至 2026-12”。")
P("第四，外部采集样本小且平台不完全匹配。Amazon 欧洲站/Shopee 新加坡站 6 条商品页只用于形成价格带假设，TikTok Shop UK 因地区/登录限制未采集；不能用这 6 条替代平台级价格指数，也不能用外部评分替代内部质量数据。")
P("第五，生命周期阈值是规则而非因果。斜率 0.08、近 6 个月窗口、3 个月均销中位数都是人为设定；换窗口或阈值，分层会变。报告只把分层当“排优先级”，不当“预测”。后续可用滚动窗口与生存模型做稳健性检验，但当前数据长度不够。")

# ================= 附录 =================
doc.add_page_break()
Hh("附录 A　八张口径卡",1)
P("完整字段（业务问题、备选、选择理由、量化影响、证据位置）见《05_过程材料/02_口径卡.csv》；下表保留决策与影响，便于答辩翻阅。")
cards=[
 ("K1 汇率时点","订单日汇率；月末仅对照","GMV 13,386,304.25 vs 13,345,732.26，差 +40,571.99（+0.30%）"),
 ("K2 退款归属","原订单月；退货按 sale 截断","退款 466,586.70→484,228.50，差 +17,641.80；贡献率 +0.13pp"),
 ("K3 同款异码","P005B→P005 合并","合并 GMV 275,788.79、贡献 90,585.93、3,162 件；避免双排名"),
 ("K4 在途库存","只用月末在手；在途单列","在手 5,557 件/413,307.12 元；含在途 8,182 件/608,742.81 元（+47.3%）"),
 ("K5 退款汇率","订单日汇率，与收入同口径","退款 484,228.50 vs 退款日 491,301.50，差 +7,073.00（+1.46%）"),
 ("K6 广告汇率","订单日汇率，与销售同口径","广告 828,318.03 vs 月末 825,623.68，差 +2,694.35（+0.33%）"),
 ("K7 时间窗口","份额只用同口径 18 个月","TikTok 33.54% vs naive 21 个月 47.13%（+13.59pp）"),
 ("K8 原因归并","7 类归并为 5 类","质量 73（17.90%）；不喜欢 83 升第 2；物流 88 仍第 1"),
]
T(["编号/主题","本报告选择","量化影响"],cards,[3.4,6.2,6.3],fs=8.4,align_left=True)
P("四类必答问题的对应关系：汇率时点 K1；退款归属 K2；跨编码合并 K3；在途库存 K4。其余四张是本次数据特有的补充：退款金额汇率 K5、广告汇率 K6、时间窗口 K7、退货原因归并 K8。")

Hh("附录 B　过程材料与复现",1)
P("项目根目录按“学号_姓名_题目编号”组织，交付包结构如下：")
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
], [5.3,7.2,3.4],fs=8.2,align_left=True)
P("复现顺序：① 把 7 个官方 CSV 放入 01_数据/原始数据；② 运行 01_build.py，生成清洗后数据与审计 JSON；③ 运行 02_metrics.py，生成 20_metrics.json 与 10—14 表；④ 运行 03_charts.py、04_hand_excel.py、05_cards.py、06_app.py；⑤ 运行 07_report.py，用 LibreOffice 转 PDF。所有脚本用相对路径，不依赖本机绝对路径。")
P("GitHub 仓库：https://github.com/yingjiangkaifeiji/ecom-selection-lifecycle-202471019（公开仓库，含代码、清洗数据与报告；不覆盖 202471017 的仓库）。")

Hh("附录 C　AI 纠错记录",1)
P("完整表见《05_过程材料/06_AI纠错记录.csv》，这里保留 5 条，每条都写清“错在哪、怎么发现、修正后结论怎么变”。",after=2)
ai=[
 ("A1 跨币种混算","AI 建议三种本币金额直接相加再算份额","拒绝；逐笔按订单日汇率折 CNY","USD/SGD/GBP 量纲不同；修正后 Amazon 33.37%、Shopee 33.09%、TikTok 33.54%"),
 ("A2 汇率时点","初版用月末汇率折算全期","改为订单日；月末只做对照","月末 GMV 13,345,732.26，比订单日低 40,571.99，且与手算 41,359.75 对不上"),
 ("A3 字段误读","把延展期成本 1,342,312.22 当作贡献，写成 39.02%","重算贡献 1,768,433.84、51.40%；I1 由加强改减弱","字段错位会把 51.4% 误写成 39.0%，足以反转结论"),
 ("A4 库存金额","给出 1,092,055 元“唯一口径”","改为 413,307.12 元；在途 195,435.69 元单列","1,092,055 无法从任何表复算；413,307.12 可由最后快照×成本复算"),
 ("A5 图表配色","平台颜色按排序位置赋值，TikTok 被画成蓝色","按平台名显式映射并重出图 2","颜色错配会让读者把 TikTok 误认成 Amazon"),
]
T(["编号/类型","AI 原文/错误","修正","依据与结论变化"],ai,[3.2,5.3,4.1,3.6],fs=8.1,align_left=True)

doc.add_page_break()
Hh("附录 D　答辩速查",1)
P("随机抽“平台×品类”时，先报三个数字：GMV、净贡献率、退款率；再报与上月对比的方向。下表是基础期 15 个平台×品类切片，答辩时按抽到的组合取行；与上月对比在看板选“2026 下半年（至 11 月）”与“2026 上半年”两次筛选，读同一行的变化。")
T(["平台","品类","GMV（万元）","净贡献率","退款率","广告占比"], [
 ("Amazon-US","户外露营","103.9","52.7%","3.7%","5.6%"),
 ("Amazon-US","家居收纳","95.3","52.4%","2.7%","5.8%"),
 ("Amazon-US","健身器材","97.2","50.8%","3.8%","5.7%"),
 ("Amazon-US","厨房小电","81.2","51.7%","4.6%","7.0%"),
 ("Amazon-US","宠物用品","69.2","50.4%","3.5%","7.2%"),
 ("Shopee-SG","户外露营","99.3","53.6%","2.5%","4.3%"),
 ("Shopee-SG","家居收纳","87.5","52.5%","4.7%","4.7%"),
 ("Shopee-SG","健身器材","100.4","52.4%","4.0%","4.2%"),
 ("Shopee-SG","厨房小电","82.5","54.4%","2.8%","5.2%"),
 ("Shopee-SG","宠物用品","73.3","53.2%","2.2%","5.4%"),
 ("TikTokShop-UK","户外露营","100.9","51.4%","3.6%","6.6%"),
 ("TikTokShop-UK","家居收纳","95.7","49.8%","4.6%","7.4%"),
 ("TikTokShop-UK","健身器材","94.7","49.9%","3.9%","7.1%"),
 ("TikTokShop-UK","厨房小电","76.5","50.3%","4.0%","8.6%"),
 ("TikTokShop-UK","宠物用品","81.1","48.7%","3.6%","9.1%"),
], [3.4,3.4,3.2,3.0,2.8,2.8],fs=8.4)
P("答辩口径：① 任何数字先带时间窗与平台；② 贡献是“未扣佣金/履约”的贡献毛利；③ 库存缺失就说“缺失”，不估算；④ 延展期退款率低估，不跟 18 个月直接比；⑤ 份额只用同口径 18 个月。")

doc.save(OUT)
print("saved",OUT)
