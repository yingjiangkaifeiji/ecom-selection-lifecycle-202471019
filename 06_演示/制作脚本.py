# -*- coding: utf-8 -*-
"""生成 202471019 题目G 演示视频的静态帧与时间线（可复跑）。"""
from PIL import Image, ImageDraw, ImageFont, ImageFilter
import pathlib, json, subprocess, textwrap

W,H=1920,1080
BASE=pathlib.Path(__file__).resolve().parent.parent
FR=BASE/'06_演示'/'帧'; FR.mkdir(exist_ok=True)
NAVY=(31,58,95); ORANGE=(200,107,60); INK=(31,41,55); GREY=(107,114,128); BG=(247,246,242); LINE=(226,230,235)
REG='/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc'
BOLD='/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc'
def F(sz,b=False): return ImageFont.truetype(BOLD if b else REG, sz, index=2)

def wrap(d,txt,font,maxw):
    out=[]; line=''
    for ch in txt:
        if ch=='\n':
            out.append(line); line=''; continue
        if d.textlength(line+ch,font=font)<=maxw: line+=ch
        else: out.append(line); line=ch
    if line: out.append(line)
    return out

def canvas(chapter=''):
    im=Image.new('RGB',(W,H),BG); d=ImageDraw.Draw(im)
    d.rectangle([0,0,W,58],fill=NAVY)
    d.text((60,16),'题目G · 跨境电商选品与商品生命周期分析助手',font=F(22),fill=(255,255,255))
    d.text((W-330,16),'彭文茜 · 202471019',font=F(22),fill=(255,255,255))
    if chapter:
        d.text((60,82),chapter,font=F(20,True),fill=ORANGE)
    return im,d

def shadow_card(im,img,box,radius=14):
    x,y,w,h=box
    layer=Image.new('RGBA',(w+30,h+30),(0,0,0,0)); d=ImageDraw.Draw(layer)
    d.rounded_rectangle([15,15,w+15,h+15],radius=radius,fill=(0,0,0,55))
    layer=layer.filter(ImageFilter.GaussianBlur(10))
    im.paste(layer,(x-15,y-15),layer)
    img=img.convert('RGB')
    # cover fit
    r=max(w/img.width,h/img.height); nw,nh=int(img.width*r+0.5),int(img.height*r+0.5)
    img=img.resize((nw,nh),Image.LANCZOS)
    left=(nw-w)//2; top=(nh-h)//2
    img=img.crop((left,top,left+w,top+h))
    mask=Image.new('L',(w,h),0); ImageDraw.Draw(mask).rounded_rectangle([0,0,w,h],radius=radius,fill=255)
    im.paste(img,(x,y),mask)

def fit_contain(im,img,box,radius=12,bg=(255,255,255)):
    x,y,w,h=box
    img=img.convert('RGB'); r=min(w/img.width,h/img.height)
    nw,nh=int(img.width*r),int(img.height*r)
    img=img.resize((nw,nh),Image.LANCZOS)
    px=x+(w-nw)//2; py=y+(h-nh)//2
    layer=Image.new('RGB',(w,h),bg)
    layer.paste(img,(px-x,py-y))
    mask=Image.new('L',(w,h),0); ImageDraw.Draw(mask).rounded_rectangle([0,0,w,h],radius=radius,fill=255)
    im.paste(layer,(x,y),mask)

def bullets(d,items,x,y,w,fs=22,gap=18):
    for it in items:
        d.ellipse([x,y+9,x+10,y+19],fill=ORANGE)
        lines=wrap(d,it,F(fs),w-30)
        for j,l in enumerate(lines):
            d.text((x+26,y+j*(fs+8)),l,font=F(fs),fill=INK)
        y+=len(lines)*(fs+8)+gap

def report_frame(page,chapter,title,items,out,side_note=None):
    im,d=canvas(chapter)
    d.text((70,112),title,font=F(38,True),fill=NAVY)
    fit_contain(im,Image.open(page),(70,185,690,830),radius=6)
    d.rounded_rectangle([70,185,760,1015],radius=8,outline=LINE,width=2)
    x=820
    d.text((x,196),'这一页说明什么',font=F(24,True),fill=ORANGE)
    bullets(d,items,x,248,1010,fs=23,gap=22)
    if side_note:
        d.rounded_rectangle([x,880,1840,990],radius=10,fill=(255,255,255),outline=LINE,width=2)
        d.text((x+22,900),side_note,font=F(21),fill=GREY)
    im.save(out)

def screen_frame(img,chapter,title,items,out):
    im,d=canvas(chapter)
    d.text((70,100),title,font=F(34,True),fill=NAVY)
    d.rounded_rectangle([55,160,1300,900],radius=10,fill=(255,255,255),outline=LINE,width=2)
    fit_contain(im,Image.open(img),(65,170,1225,720),radius=6)
    d.text((1360,205),'看板在做什么',font=F(24,True),fill=ORANGE)
    bullets(d,items,1360,260,480,fs=21,gap=24)
    im.save(out)

def table_frame(img,chapter,title,items,out):
    im,d=canvas(chapter)
    d.text((70,100),title,font=F(34,True),fill=NAVY)
    d.rounded_rectangle([55,160,1865,790],radius=10,fill=(255,255,255),outline=LINE,width=2)
    src=Image.open(img).convert('RGB')
    bg=Image.new('RGB',src.size,(255,255,255))
    from PIL import ImageChops
    bbox=ImageChops.difference(src,bg).getbbox()
    if bbox:
        pad=12; src=src.crop((max(0,bbox[0]-pad),max(0,bbox[1]-pad),min(src.width,bbox[2]+pad),min(src.height,bbox[3]+pad)))
    fit_contain(im,src,(65,170,1790,610),radius=6)
    bullets(d,items,80,825,1760,fs=22,gap=10)
    im.save(out)

def title_frame(out):
    im=Image.new('RGB',(W,H),NAVY); d=ImageDraw.Draw(im)
    d.rectangle([0,0,18,H],fill=ORANGE)
    d.text((110,160),'《商务智能》课程期末大作业',font=F(28),fill=(210,220,235))
    d.text((110,235),'跨境电商选品与',font=F(74,True),fill=(255,255,255))
    d.text((110,335),'商品生命周期分析助手',font=F(74,True),fill=(255,255,255))
    d.text((110,470),'题目G · 官方发放数据版',font=F(30),fill=(230,236,245))
    d.line([110,545,760,545],fill=ORANGE,width=4)
    d.text((110,590),'彭文茜   202471019',font=F(34,True),fill=(255,255,255))
    d.text((110,645),'24级电商（商务智能方向）班   指导教师：孙智广',font=F(24),fill=(210,220,235))
    d.text((110,720),'分析期 2025-06—2026-11（TikTok 延展至 2027-02）  ·  5,772 行销售  ·  180 个 SKU-平台',font=F(21),fill=(190,205,225))
    # 封面缩略图
    cover=Image.open(BASE/'04_报告/图表/图2_平台GMV与贡献率.png').convert('RGB')
    fit_contain(im,cover,(1130,180,730,660),radius=12)
    d.rounded_rectangle([1130,180,1860,840],radius=12,outline=(120,145,175),width=2)
    d.text((110,980),'演示视频 · 数据、口径、看板与结论稳定性',font=F(20),fill=(170,188,210))
    im.save(out)

def closing_frame(out):
    im=Image.new('RGB',(W,H),BG); d=ImageDraw.Draw(im)
    d.rectangle([0,0,18,H],fill=ORANGE)
    d.text((110,240),'一套可复核的口径，',font=F(56,True),fill=NAVY)
    d.text((110,325),'一个能答辩的看板。',font=F(56,True),fill=NAVY)
    d.line([110,430,800,430],fill=ORANGE,width=4)
    d.text((110,480),'报告 11 页正文 + 3 页附录  ·  5 条可证伪洞察  ·  15 格稳定性表  ·  10 项对账差异为 0',font=F(23),fill=INK)
    d.text((110,530),'所有数字可由 01_build.py → 02_metrics.py 复算；外部采集只用于假设，不替代内部数据。',font=F(21),fill=GREY)
    d.text((110,650),'彭文茜 · 202471019 · 题目G',font=F(28,True),fill=NAVY)
    d.text((110,700),'2026 年 12 月',font=F(22),fill=GREY)
    im.save(out)

# ---- 生成帧 ----
title_frame(FR/'00_标题.png')
screen_frame('/tmp/dash_top.png','01  先看结果：18 个月、3 个平台','看板默认态：1,338.6 万元 GMV，51.7% 净贡献率',
           ['筛选器五类联动：平台、品类、时间、生命周期、动作。','库存 KPI：40 / 60 个 SKU 有快照。','图表与 180 行明细共用同一份清洗数据。'],FR/'01_看板默认.png')
report_frame('/tmp/rp/p-04.png','02  数据体检与手算','先体检，再计算：五类质量问题全部保留',[
    '销售主键 5,772 行无重复；P005/P005B 同款异码合并为 60 个 SKU。',
    '退货 402 行对应 390 个 sale_id；按 sale 截断，2,859→2,806 件。',
    '手算 P003/Amazon-US/2025-09：9 笔、149 件，GMV 41,359.75 元。'],FR/'02_数据体检.png',
    side_note='口径：订单日汇率、退款归订单月、退货按 sale 截断' )
table_frame('/tmp/hw/h-1.png','03  逐笔手算：四个指标能对上','P003 / Amazon-US / 2025-09：每一笔都可核',
           ['本地销售额 USD 5,731.31；订单日汇率折 GMV 41,359.75 元。','广告 USD 602.52 → 4,351.35 元，广告占比 10.52%。','退货 3 件、退款 862.83 元；件数退款率 2.013%，金额 2.086%。'],FR/'03_手算.png')
report_frame('/tmp/rp/p-08.png','04  平台与品类：规模第一不等于利润第一','TikTok GMV 第一，净贡献率却垫底',[
    'TikTok 33.54% GMV、50.08% 贡献率；广告 7.68%、退款 3.94% 均最高。',
    'Shopee GMV 最低，贡献率最高 53.21%，广告只占 4.69%。',
    '五个品类贡献率只差 1.82 个百分点，差距主要在平台与 SKU。'],FR/'04_平台品类.png')
report_frame('/tmp/rp/p-09.png','05  180 个 SKU-平台：加推、维持、观察、淘汰','加推 13 个，只占 GMV 11.16%，不是“堆头部”',[
    '成长 65、衰退 62、长尾 29、成熟 24、导入 0。',
    '加推 13 个合计 GMV 149.4 万元、贡献 91.3 万元。',
    '淘汰 58 个合计 GMV 302.6 万元，清库存优先于一刀切。'],FR/'05_分层.png')
table_frame(str(BASE/'04_报告/图表/图4_生命周期分布.png'),'05  生命周期：近 6 个月窗口','成长 65 个、衰退 62 个、长尾 29 个、成熟 24 个',[
    '这张图是近 6 个月窗口，和表 7 的 18 个月口径不同，不能混读。',
    '成长组合计 161.4 万元、衰退 150.9 万元；长尾 43.8 万元是清仓来源。'],FR/'05b_生命周期.png')
report_frame('/tmp/rp/p-12.png','06  变更响应：延展期、汇率、退款归属','三件事都重跑，不是改一句话',[
    '延展 3 个月只有 TikTok 有数据：naive 份额 33.54%→47.13% 是覆盖假象。',
    '2027-01 固定 9.1 汇率 GMV 少 5.86 万元；汇率贡献 +5.37%。',
    '退款改订单月后多 1.76 万元，平台排序不变，月度退款率会反转。'],FR/'06_变更.png')
screen_frame('/tmp/dash_ext.png','07  看板里直接看覆盖提醒','切到“TikTok 延展期”，先弹出假象提醒',
           ['KPI 变成 344.0 万元 GMV、51.4% 贡献率、退款 0.0%（无退货数据，偏低）。','页面明写：2026-12—2027-02 只有 TikTok 有销售，份额不能当真实变化。','同口径 18 个月仍是 33.54%，对外汇报必须写清楚。'],FR/'07_延展提醒.png')
report_frame('/tmp/rp/p-11.png','08  五条洞察：每条都带证伪条件','高广告没有买来利润；退款主因不是质量',[
    '广告占比 >12% 的 35 个 SKU-平台：贡献率中位数 36.67% vs 全体 49.11%。',
    '退款件数：物流 24.14% + 尺码 17.13% = 41.27%；质量仅 17.90%。',
    '每条都写“现象—证据—原因假设—行动—预期影响—证伪条件”。'],FR/'08_洞察.png')
table_frame('/tmp/cards2.png','09  八张口径卡：换口径会差多少','K1—K8：选择、备选、量化影响、证据位置',
           ['汇率时点：订单日 13,386,304.25 vs 月末 13,345,732.26，差 40,571.99 元（0.30%）。','退款归属：466,586.70→484,228.50，差 17,641.80 元；贡献率 +0.13pp。','P005 合并后 GMV 275,788.79 元、贡献 90,585.93 元、3,162 件。'],FR/'09_口径卡.png')
report_frame('/tmp/rp/p-13.png','10  边界：哪些话不能说满','五条限制写在报告里，也写进看板',[
    '贡献毛利未扣佣金、履约、支付手续费，不等于净利润。',
    '库存只覆盖 40/60 个 SKU；无快照的 20 个占近 6 个月 GMV 31.43%。',
    '延展期退货只到 2026-12，退款率 2.88% 是低估；生命周期是规则不是预测。'],FR/'10_边界.png')
table_frame('/tmp/ai2.png','11  AI 纠错：五处错误都留痕','跨币种、汇率时点、字段误读、库存汇总、图表映射',
           ['A1 三种币种直接相加 → 逐笔按订单日汇率折 CNY。','A3 把商品成本 1,342,312.22 当贡献 → 重算 1,768,433.84 元 / 51.40%。','A4 库存 1,092,055 元 → 只用 40 个有快照 SKU，413,307.12 元。'],FR/'11_AI纠错.png')
screen_frame('/tmp/dash_top5.png','05b  点一下“加推候选 Top 5”，名单直接落到明细','评分降序不是“拍脑袋”，每个 SKU 都能追到证据',[
    'P019/Shopee 85.3、P031/Shopee 81.7、P059/Shopee 81.0 排前三。',
    '13 个加推里 Shopee 7 个、TikTok 4 个、Amazon 2 个；缺库存的 SKU 明确标“缺失”。'],FR/'05c_加推候选.png')
report_frame('/tmp/rp/p-16.png','12  答辩速查：15 个平台×品类切片','附录 D：随机抽一个组合，先报三个数',[
    '每个切片给出 GMV、净贡献率、退款率、广告占比。',
    '再按“2025 下半年”与“2026 上半年”两次筛选，说明同一条目的变化。',
    '任何数字先问时间窗与平台；贡献是“未扣佣金/履约”的毛利。'],FR/'12_答辩速查.png')
closing_frame(FR/'13_结尾.png')

# ---- 时间线 ----
A=[BASE/'06_演示/音频'/f's{i}.wav' for i in range(1,7)]
durs=[]
for a in A:
    out=subprocess.check_output(['ffprobe','-v','error','-show_entries','format=duration','-of','csv=p=0',str(a)],text=True)
    durs.append(float(out.strip()))
print('audio durs',durs,sum(durs))
GAP=0.6; LEAD=0.8
starts=[]; t=LEAD
for x in durs: starts.append(t); t+=x+GAP
total=t-GAP
print('total',total,'starts',starts)

# 组装音频（静音+段落）
sil=lambda s: f'aevalsrc=0:d={s}:s=44100'
inputs=[]; filt=[]
inputs += ['-f','lavfi','-i',sil(LEAD)]
filt.append(f'[0:a]aresample=44100,pan=stereo|c0=c0|c1=c0[a0]')
idx=1
for i,a in enumerate(A):
    inputs += ['-i',str(a)]
    filt.append(f'[{idx}:a]aresample=44100,pan=stereo|c0=c0|c1=c0[a{idx}]')
    idx+=1
    if i<5:
        inputs += ['-f','lavfi','-i',sil(GAP)]
        filt.append(f'[{idx}:a]aresample=44100,pan=stereo|c0=c0|c1=c0[a{idx}]')
        idx+=1
labels=''.join(f'[a{i}]' for i in range(idx))
filt.append(f'{labels}concat=n={idx}:v=0:a=1[out]')
subprocess.run(['ffmpeg','-y']+inputs+['-filter_complex',';'.join(filt),'-map','[out]',str(BASE/'06_演示/音频/旁白合轨.wav')],check=True,stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL)

json.dump({'durs':durs,'starts':starts,'total':total},open(FR/'timeline.json','w'),ensure_ascii=False,indent=2)
print('frames done')
