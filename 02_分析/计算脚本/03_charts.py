# -*- coding: utf-8 -*-
import json, os, numpy as np, pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch
from matplotlib import font_manager

ROOT=os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
MID=os.path.join(ROOT,"02_分析","中间结果"); OUT=os.path.join(ROOT,"04_报告","图表"); os.makedirs(OUT,exist_ok=True)
D=json.load(open(os.path.join(MID,"20_metrics.json"),encoding="utf-8"))
f=pd.read_csv(os.path.join(MID,"13_SKU平台评分.csv"))

def setfont():
    cands=["Noto Sans CJK SC","Noto Sans CJK JP","WenQuanYi Zen Hei","SimHei","Microsoft YaHei"]
    names={x.name for x in font_manager.fontManager.ttflist}
    for c in cands:
        if c in names: return c
    return "DejaVu Sans"
FONT=setfont()
plt.rcParams["font.family"]=FONT
plt.rcParams["axes.unicode_minus"]=False
C={"amazon":"#3D6E8F","shopee":"#5B8C78","tiktok":"#C98B5E","grey":"#8A8A8A","red":"#B4553F","grid":"#D9D9D9","dark":"#24424A"}

def clean(ax):
    for s in ["top","right"]: ax.spines[s].set_visible(False)
    ax.grid(axis="y",color=C["grid"],lw=.6,alpha=.7); ax.set_axisbelow(True)

# 图1 流水线
fig,ax=plt.subplots(figsize=(9.6,2.0),dpi=300)
ax.set_xlim(0,10); ax.set_ylim(0,2); ax.axis("off")
steps=[("原始 5 表\n+ 增量",0.3),("清洗与\n同款合并",2.2),("月/SKU\n指标",4.1),("评分卡与\n生命周期",6.0),("看板与\n报告",7.9)]
for i,(t,x) in enumerate(steps):
    box=FancyBboxPatch((x,0.55),1.55,0.9,boxstyle="round,pad=0.04,rounding_size=0.12",fc="#EEF4F2" if i<4 else "#E3EFEA",ec=C["dark"],lw=1)
    ax.add_patch(box); ax.text(x+0.775,1.0,t,ha="center",va="center",fontsize=9,color=C["dark"])
    if i<4:
        ax.add_patch(FancyArrowPatch((x+1.57,1.0),(x+1.86,1.0),arrowstyle="-|>",mutation_scale=9,lw=1,color=C["dark"]))
ax.text(5,0.18,"每一步落盘：01_数据 / 02_分析 / 04_报告；脚本 01→02 可重跑",ha="center",fontsize=7.5,color=C["grey"])
plt.tight_layout(); plt.savefig(os.path.join(OUT,"图1_分析流水线.png"),bbox_inches="tight"); plt.close()

# 图2 平台
p=pd.DataFrame(D["platform"]).sort_values("gmv",ascending=False)
fig,ax=plt.subplots(figsize=(7.6,3.4),dpi=300)
x=np.arange(len(p)); cmap={"Amazon-US":C["amazon"],"Shopee-SG":C["shopee"],"TikTokShop-UK":C["tiktok"]}
bars=ax.bar(x,p.gmv/1e4,width=.52,color=[cmap[k] for k in p.platform])
ax.set_xticks(x); ax.set_xticklabels(p.platform,fontsize=9); ax.set_ylabel("GMV（万元）",fontsize=9)
for b,v in zip(bars,p.gmv/1e4): ax.text(b.get_x()+b.get_width()/2,v+4,f"{v:.1f}",ha="center",fontsize=8)
ax2=ax.twinx(); ax2.plot(x,p.margin*100,"o-",color=C["red"],lw=1.4,ms=5)
for i,v in enumerate(p.margin*100): ax2.text(i,v+0.5,f"{v:.1f}%",ha="center",fontsize=7.5,color=C["red"])
ax2.set_ylabel("净贡献率（%）",fontsize=9,color=C["red"]); ax2.set_ylim(46,56); ax2.tick_params(labelsize=8)
clean(ax); ax.set_ylim(0,520)
plt.tight_layout(); plt.savefig(os.path.join(OUT,"图2_平台GMV与贡献率.png"),bbox_inches="tight"); plt.close()

# 图3 品类
c=pd.DataFrame(D["category"]).sort_values("gmv",ascending=False)
fig,ax=plt.subplots(figsize=(7.8,3.5),dpi=300)
x=np.arange(len(c)); bars=ax.bar(x,c.gmv/1e4,width=.52,color="#5B8C78")
ax.set_xticks(x); ax.set_xticklabels(c.category,fontsize=9); ax.set_ylabel("GMV（万元）",fontsize=9)
for b,v in zip(bars,c.gmv/1e4): ax.text(b.get_x()+b.get_width()/2,v+5,f"{v:.1f}",ha="center",fontsize=8)
ax2=ax.twinx(); ax2.plot(x,c.margin*100,"o-",color=C["tiktok"],lw=1.4,ms=5)
for i,v in enumerate(c.margin*100): ax2.text(i,v+0.35,f"{v:.1f}%",ha="center",fontsize=7.5,color=C["tiktok"])
ax2.set_ylabel("净贡献率（%）",fontsize=9,color=C["tiktok"]); ax2.set_ylim(47,55)
clean(ax); ax.set_ylim(0,350)
plt.tight_layout(); plt.savefig(os.path.join(OUT,"图3_品类GMV与贡献率.png"),bbox_inches="tight"); plt.close()

# 图4 生命周期
L=[("成长",65,161.4),("衰退",62,150.9),("长尾",29,43.8),("成熟",24,96.5)]
fig,ax=plt.subplots(figsize=(7.4,3.2),dpi=300)
x=np.arange(len(L)); b=ax.bar(x,[v[1] for v in L],width=.5,color=["#5B8C78","#C98B5E","#9A9A9A","#3D6E8F"])
ax.set_xticks(x); ax.set_xticklabels([v[0] for v in L],fontsize=9); ax.set_ylabel("SKU-平台数（个）",fontsize=9)
for i,v in enumerate(L): ax.text(i,v[1]+1.5,f"{v[1]} 个\n{v[2]:.1f} 万",ha="center",fontsize=8)
clean(ax); ax.set_ylim(0,80)
plt.tight_layout(); plt.savefig(os.path.join(OUT,"图4_生命周期分布.png"),bbox_inches="tight"); plt.close()

# 图5 广告与贡献
fig,ax=plt.subplots(figsize=(8.0,3.8),dpi=300)
colors={"加推":"#5B8C78","维持":"#3D6E8F","观察":"#C9A227","淘汰":"#B4553F"}
for act,g in f.groupby("action"):
    ax.scatter(g.ad_rate6*100,g.margin6*100,s=np.clip(g.gmv6/700,6,70),alpha=.65,color=colors.get(act,C["grey"]),label=act,edgecolor="white",linewidth=.4)
ax.axvline(12,color=C["red"],ls="--",lw=1); ax.text(12.2,66,"广告占比 12%",fontsize=7.5,color=C["red"])
ax.set_xlabel("近 6 个月广告费 / GMV（%）",fontsize=9); ax.set_ylabel("近 6 个月净贡献率（%）",fontsize=9)
ax.legend(fontsize=7,ncol=4,frameon=False,loc="lower right")
clean(ax)
plt.tight_layout(); plt.savefig(os.path.join(OUT,"图5_广告强度与贡献率.png"),bbox_inches="tight"); plt.close()

# 图6 变更：份额 + 1月汇率
fig,(ax1,ax2)=plt.subplots(1,2,figsize=(9.8,3.3),dpi=300,gridspec_kw={"width_ratios":[1.35,1]})
base={x["platform"]:x["share"]*100 for x in D["platform"]}
full={x["platform"]:x["share"]*100 for x in D["full_platform"]}
plats=list(base.keys()); x=np.arange(len(plats)); w=.35
ax1.bar(x-w/2,[base[k] for k in plats],w,label="原期 18 个月",color="#9DBFB4")
ax1.bar(x+w/2,[full[k] for k in plats],w,label="并入延展期 21 个月",color="#3D6E8F")
for i,k in enumerate(plats):
    ax1.text(i-w/2,base[k]+1,f"{base[k]:.1f}",ha="center",fontsize=7)
    ax1.text(i+w/2,full[k]+1,f"{full[k]:.1f}",ha="center",fontsize=7)
ax1.set_xticks(x); ax1.set_xticklabels(plats,fontsize=8); ax1.set_ylabel("GMV 份额（%）",fontsize=9); ax1.set_ylim(0,55)
ax1.legend(fontsize=7,frameon=False); clean(ax1)
fx=D["fx"]
vals=[fx["const_gmv"]/1e4,fx["jan_gmv"]/1e4,fx["month_end_gmv"]/1e4]
labels=["月初固定 9.1","下单日汇率","月末 10.101"]
b=ax2.bar(range(3),vals,color=["#9DBFB4","#5B8C78","#C98B5E"],width=.55)
for i,v in enumerate(vals): ax2.text(i,v+1.2,f"{v:.1f}",ha="center",fontsize=8)
ax2.set_xticks(range(3)); ax2.set_xticklabels(labels,fontsize=7.5); ax2.set_ylabel("2027-01 TikTok GMV（万元）",fontsize=8); ax2.set_ylim(0,135)
clean(ax2)
plt.tight_layout(); plt.savefig(os.path.join(OUT,"图6_延展份额与汇率.png"),bbox_inches="tight"); plt.close()
print("charts", os.listdir(OUT))
