# -*- coding: utf-8 -*-
import pandas as pd, numpy as np, json, os
from collections import OrderedDict

ROOT=os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
OUT=os.path.join(ROOT,"01_数据","清洗后数据"); MID=os.path.join(ROOT,"02_分析","中间结果")
s=pd.read_csv(os.path.join(OUT,"sales_clean.csv"),parse_dates=["date"])
s["ym"]=s.date.dt.strftime("%Y-%m")
r=pd.read_csv(os.path.join(OUT,"returns_clean.csv"),parse_dates=["order_date","return_date"])
r["oym"]=pd.to_datetime(r.order_month.astype(str)+"-01").dt.strftime("%Y-%m")
r["rym"]=pd.to_datetime(r.return_month.astype(str)+"-01").dt.strftime("%Y-%m")
p=pd.read_csv(os.path.join(OUT,"products_clean.csv"),parse_dates=["launch_date"])
p["pid"]=p.product_id.replace({"P005B":"P005"}); p=p.drop_duplicates("pid").set_index("pid")
inv=pd.read_csv(os.path.join(OUT,"inventory_clean.csv"),parse_dates=["snapshot_date"])
inv["pid"]=inv.product_id.replace({"P005B":"P005"})
inv_last=inv[inv.snapshot_date==inv.snapshot_date.max()].drop_duplicates("pid").set_index("pid")

base=s[~s.is_ext].copy(); ext=s[s.is_ext].copy()
base_months=sorted(base.ym.unique()); all_months=sorted(s.ym.unique())
def R(df, months, mode="order", cutoff=None):
    d=r.copy()
    if cutoff is not None: d=d[d.rym<=cutoff]
    key="oym" if mode=="order" else "rym"
    return d[d[key].isin(months)]

def kpi(df, rets):
    gmv=df.gmv_cny.sum(); ad=df.ad_cny.sum(); cogs=df.cogs_cny.sum(); units=df.units.sum()
    refund=rets.refund_cap.sum(); runits=rets.units_cap.sum(); net=gmv-refund; contrib=net-cogs-ad
    return OrderedDict(gmv=round(gmv,2), refund=round(refund,2), net=round(net,2), cogs=round(cogs,2),
        ad=round(ad,2), contrib=round(contrib,2), margin=round(contrib/net,6) if net else 0,
        refund_rate=round(refund/gmv,6) if gmv else 0, refund_units_rate=round(runits/units,6) if units else 0,
        ad_rate=round(ad/gmv,6) if gmv else 0, units=int(units), rows=int(len(df)))

base_final=kpi(base,R(base,base_months,"order"))
base_retmonth=kpi(base,R(base,base_months,"return",cutoff="2026-11"))
full_final=kpi(s,R(s,all_months,"order"))

# 平台/品类（原期，订单月退款）
def group_summary(df,rets,by):
    g=df.groupby(by).agg(gmv=("gmv_cny","sum"),ad=("ad_cny","sum"),cogs=("cogs_cny","sum"),units=("units","sum"),rows=("sale_id","count")).reset_index()
    rr=rets.merge(df[[by[0] if isinstance(by,list) else by,"sale_id"]].drop_duplicates(),on="sale_id",how="left") if False else rets
    # returns already have platform/pid; map category if needed
    if by=="platform": g["refund"]=rets.groupby("platform").refund_cap.sum().reindex(g.platform).fillna(0).values
    else:
        rr=rets.merge(p[["category"]],left_on="pid",right_index=True,how="left")
        g["refund"]=rr.groupby("category").refund_cap.sum().reindex(g.category).fillna(0).values
    g["net"]=g.gmv-g.refund; g["contrib"]=g.net-g.cogs-g.ad; g["margin"]=g.contrib/g.net
    g["share"]=g.gmv/g.gmv.sum(); g["refund_rate"]=g.refund/g.gmv; g["ad_rate"]=g.ad/g.gmv
    return g
rb=R(base,base_months,"order")
plat_sum=group_summary(base,rb,"platform")
cat_sum=group_summary(base,rb,"category")

# 月度
monthly=base.groupby("ym").agg(gmv=("gmv_cny","sum"),ad=("ad_cny","sum"),cogs=("cogs_cny","sum"),units=("units","sum")).reset_index()
mr=rb.groupby("oym").refund_cap.sum().rename("refund").reset_index().rename(columns={"oym":"ym"})
monthly=monthly.merge(mr,on="ym",how="left").fillna({"refund":0})
monthly["net"]=monthly.gmv-monthly.refund; monthly["contrib"]=monthly.net-monthly.cogs-monthly.ad; monthly["margin"]=monthly.contrib/monthly.net

# SKU-平台：近6个月
months6=["2026-06","2026-07","2026-08","2026-09","2026-10","2026-11"]
m=base.groupby(["pid","platform","ym"]).agg(gmv=("gmv_cny","sum"),ad=("ad_cny","sum"),cogs=("cogs_cny","sum"),units=("units","sum")).reset_index()
keys=m[["pid","platform"]].drop_duplicates()
full6=keys.merge(pd.DataFrame({"ym":months6}),how="cross").merge(m,on=["pid","platform","ym"],how="left").fillna({"gmv":0,"ad":0,"cogs":0,"units":0})
rf=rb[rb.oym.isin(months6)].groupby(["pid","platform","oym"]).refund_cap.sum().reset_index().rename(columns={"oym":"ym"})
full6=full6.merge(rf,on=["pid","platform","ym"],how="left").fillna({"refund_cap":0})
rows=[]
for (pid,plat_id),g in full6.groupby(["pid","platform"]):
    g=g.sort_values("ym"); y=g.gmv.values; slope=np.polyfit(np.arange(len(g)),y,1)[0] if len(g)>1 else 0; mean=y.mean()
    rows.append(dict(pid=pid,platform=plat_id,category=p.loc[pid,"category"],gmv6=g.gmv.sum(),units6=g.units.sum(),ad6=g.ad.sum(),cogs6=g.cogs.sum(),refund6=g.refund_cap.sum(),last3=y[-3:].mean(),slope=slope,slope_norm=slope/mean if mean else 0))
f=pd.DataFrame(rows)
f["net6"]=f.gmv6-f.refund6; f["contrib6"]=f.net6-f.cogs6-f.ad6
f["margin6"]=np.where(f.net6>0,f.contrib6/f.net6,0); f["refund_rate6"]=np.where(f.gmv6>0,f.refund6/f.gmv6,0); f["ad_rate6"]=np.where(f.gmv6>0,f.ad6/f.gmv6,0)
f["age"]=f.pid.map(lambda x:(pd.Timestamp("2026-11-30")-p.loc[x,"launch_date"]).days/30.44)
med=f.last3.median()
def life(row):
    if row.age<=6: return "导入"
    if row.slope_norm>0.08: return "成长"
    if row.slope_norm<-0.08: return "衰退"
    if row.last3<med: return "长尾"
    return "成熟"
f["lifecycle"]=f.apply(life,axis=1)
f["on_hand"]=f.pid.map(inv_last.on_hand); f["in_transit"]=f.pid.map(inv_last.in_transit); f["cost"]=f.pid.map(p.cost_cny)
f["stock_value"]=f.on_hand*f.cost; f["turnover"]=f.on_hand/(f.units6/6)
f["inv_missing"]=f.on_hand.isna()
f["scale_pct"]=f.gmv6.rank(pct=True); f["growth_pct"]=f.slope_norm.rank(pct=True); f["profit_pct"]=f.margin6.rank(pct=True); f["refund_pct"]=f.refund_rate6.rank(pct=True)
def invpts(x):
    if pd.isna(x): return 8
    if 1<=x<=4: return 15
    if 4<x<=6: return 10
    if 0.5<=x<1: return 7
    if x>6: return 4
    return 3
f["inv_pts"]=f.turnover.apply(invpts)
f["score"]=25*f.scale_pct+20*f.growth_pct+25*f.profit_pct+15*(1-f.refund_pct)+f.inv_pts
def act(row):
    if row.score>=70 and row.margin6>=0.50 and row.refund_rate6<=0.05 and row.lifecycle in ("成长","成熟"): return "加推"
    if row.score<40 or (row.lifecycle=="衰退" and row.margin6<0.48): return "淘汰"
    if row.score<55: return "观察"
    return "维持"
f["action"]=f.apply(act,axis=1)
# 原期全量指标加入表
fp=base.groupby(["pid","platform"]).agg(gmv=("gmv_cny","sum"),ad=("ad_cny","sum"),cogs=("cogs_cny","sum"),units=("units","sum")).reset_index()
fr=rb.groupby(["pid","platform"]).refund_cap.sum().rename("refund").reset_index()
fp=fp.merge(fr,on=["pid","platform"],how="left").fillna({"refund":0}); fp["net"]=fp.gmv-fp.refund; fp["contrib"]=fp.net-fp.cogs-fp.ad; fp["margin"]=fp.contrib/fp.net
f=f.merge(fp[["pid","platform","gmv","net","contrib","margin","units"]],on=["pid","platform"],how="left",suffixes=("","_all"))

# 退款原因
reason=rb.groupby("reason_clean").agg(units=("units_cap","sum"),refund=("refund_cap","sum")).reset_index().sort_values("units",ascending=False)
reason["unit_share"]=reason.units/reason.units.sum()

# 广告强度分组（近6月）
hi=f[f.ad_rate6>0.12]
adgroup=OrderedDict(rows=int(len(hi)),gmv_share=round(float(hi.gmv6.sum()/f.gmv6.sum()),4),median_margin=round(float(hi.margin6.median()),4),all_median=round(float(f.margin6.median()),4),median_ad=round(float(hi.ad_rate6.median()),4))

# 商品集中度与库存盲区
top10=f.nlargest(10,"gmv6"); concentration=round(float(top10.gmv6.sum()/f.gmv6.sum()),4)
miss=f[f.inv_missing]; inv_value=float((inv_last.on_hand*inv_last.index.map(p.cost_cny)).sum())
inv_gap=OrderedDict(rows=int(len(miss)),skus=int(miss.pid.nunique()),gmv_share=round(float(miss.gmv6.sum()/f.gmv6.sum()),4),stock_value=round(inv_value,2),covered_value=round(inv_value,2),missing_stock="未提供")

# 变更一：延展
ext_m=ext.groupby("ym").agg(gmv=("gmv_cny","sum"),ad=("ad_cny","sum"),cogs=("cogs_cny","sum"),units=("units","sum")).reset_index()
ext_m["contrib"]=ext_m.gmv-ext_m.cogs-ext_m.ad; ext_m["margin"]=ext_m.contrib/ext_m.gmv
full_plat=group_summary(s,R(s,all_months,"order"),"platform")
# 同口径平台（仅原期）与naive full
ext_summary=OrderedDict(rows=int(len(ext)),gmv=round(float(ext.gmv_cny.sum()),2),units=int(ext.units.sum()),ad=round(float(ext.ad_cny.sum()),2),cogs=round(float(ext.cogs_cny.sum()),2),contrib=round(float((ext.gmv_cny-ext.cogs_cny-ext.ad_cny).sum()),2),margin=round(float((ext.gmv_cny-ext.cogs_cny-ext.ad_cny).sum()/ext.gmv_cny.sum()),4),products=int(ext.pid.nunique()),months=ext_m.to_dict("records"))

# 变更二：汇率
fe=pd.read_csv(os.path.join(ROOT,"01_数据","原始数据","fx_rates_ext.csv"),parse_dates=["date"])
e=ext.copy(); jan=e[e.ym=="2027-01"]
rev_local=jan.revenue_local.sum(); gmv_actual=jan.gmv_cny.sum(); gmv_const=rev_local*9.1; gmv_me=(jan.revenue_local*10.101).sum(); avg_rate=gmv_actual/rev_local
fxinfo=OrderedDict(jan_gmv=round(gmv_actual,2),jan_units=int(jan.units.sum()),jan_rev_local=round(rev_local,2),const_gmv=round(gmv_const,2),fx_add=round(gmv_actual-gmv_const,2),fx_add_pct=round(gmv_actual/gmv_const-1,6),month_end_gmv=round(gmv_me,2),month_end_diff=round(gmv_me-gmv_actual,2),month_end_pct=round(gmv_me/gmv_actual-1,6),weighted_rate=round(avg_rate,4),dec_gmv=round(float(ext_m[ext_m.ym=="2026-12"].gmv.iloc[0]),2),jan_vs_dec=round(gmv_actual/float(ext_m[ext_m.ym=="2026-12"].gmv.iloc[0])-1,6),const_vs_dec=round(gmv_const/float(ext_m[ext_m.ym=="2026-12"].gmv.iloc[0])-1,6))

# 变更三：退款归属
ret_base=R(base,base_months,"return",cutoff="2026-11"); ret_final=rb
ref_change=OrderedDict(total_base=round(float(ret_base.refund_cap.sum()),2),total_final=round(float(ret_final.refund_cap.sum()),2),diff=round(float(ret_final.refund_cap.sum()-ret_base.refund_cap.sum()),2),dec_return=round(float(r[r.rym=="2026-12"].refund_cap.sum()),2))
ref_change["platform"]=[{"platform":k,"base":round(float(v),2),"final":round(float(ret_final[ret_final.platform==k].refund_cap.sum()),2)} for k,v in ret_base.groupby("platform").refund_cap.sum().items()]

# 手算基准 P003 / Amazon-US / 2025-09
h=base[(base.platform=="Amazon-US")&(base.pid=="P003")&(base.ym=="2025-09")].copy()
hr=r[(r.platform=="Amazon-US")&(r.pid=="P003")&(r.oym=="2025-09")]
h["ad_share_local"]=h.ad_spend_local/h.revenue_local
hand=OrderedDict(rows=h[["sale_id","date","units","unit_price_local","revenue_local","rate","gmv_cny","ad_spend_local","ad_cny"]].assign(date=h.date.dt.strftime("%Y-%m-%d")).to_dict("records"),
    units=int(h.units.sum()), revenue_local=round(float(h.revenue_local.sum()),2), gmv_cny=round(float(h.gmv_cny.sum()),2), ad_local=round(float(h.ad_spend_local.sum()),2), ad_cny=round(float(h.ad_cny.sum()),2),
    refund_units=round(float(hr.units_cap.sum()),2), refund_local=round(float(hr.refund_local_est.sum()*1),2), refund_cny=round(float(hr.refund_cap.sum()),2),
    refund_rate_units=round(float(hr.units_cap.sum()/h.units.sum()),6), refund_rate_amount=round(float(hr.refund_cap.sum()/h.gmv_cny.sum()),6), ad_rate=round(float(h.ad_cny.sum()/h.gmv_cny.sum()),6),
    month_end_gmv=round(float(h.gmv_me_cny.sum()),2), month_end_diff=round(float(h.gmv_me_cny.sum()-h.gmv_cny.sum()),2))

# 洞察稳定性表
stability=[
 {"id":"I1","insight":"TikTok 规模第一、利润垫底","C1":"减弱","C1_reason":"延展期 TikTok 贡献率 51.4%，高于原期 50.1%，但仍低于 Shopee 原期 53.2%；且无同期 Shopee/Amazon 对照、退货未覆盖 2027-01 后，规模扩张稀释利润的证据不足","C2":"不变","C2_reason":"汇率只影响 TikTok 折算 GMV，不改变成本与广告","C3":"不变","C3_reason":"退款归属只改变 1.76 万元跨期位置，平台排序不变"},
 {"id":"I2","insight":"延展后份额跳升是数据覆盖假象","C1":"加强","C1_reason":"新增 3 个月只来自 TikTok，naive 份额 33.5%→47.1%，同口径仍 33.5%","C2":"不变","C2_reason":"汇率不改变覆盖范围","C3":"不变","C3_reason":"退款口径不影响 GMV 份额"},
 {"id":"I3","insight":"2027-01 增长主要来自 GBP 升值","C1":"加强","C1_reason":"延展数据提供 2027-01 切片，实际 GMV 比固定 9.1 高 5.37%","C2":"加强","C2_reason":"月末 10.101 比下单日加权 9.589 再高 5.34%","C3":"不变","C3_reason":"退款口径不影响汇率折算"},
 {"id":"I4","insight":"高广告强度没有买来利润","C1":"减弱","C1_reason":"延展期广告占比 9.58%，高于原期 TikTok 7.68%，但延展期贡献率 51.4% 并未下降；高广告组只在原期成立，外推证据减弱","C2":"不变","C2_reason":"汇率同比例作用于 GMV 与广告","C3":"不变","C3_reason":"退款口径不改变广告占比"},
 {"id":"I5","insight":"退款主因是物流与尺码，不是质量","C1":"减弱","C1_reason":"延展期退货只到 2026-12，缺少 2027-01/02 退货，原因结构不完整","C2":"不变","C2_reason":"汇率不影响退货原因","C3":"加强","C3_reason":"按订单月归属后，2026-12 的 1.76 万元退货回到原销售月，原因与销售切片对齐"},
]

data=OrderedDict(
 generated_at=pd.Timestamp.now().strftime("%Y-%m-%d %H:%M"),
 raw_months=base_months, all_months=all_months,
 kpi_base=base_final, kpi_base_retmonth=base_retmonth, kpi_full=full_final,
 platform=plat_sum.round(6).to_dict("records"), category=cat_sum.round(6).to_dict("records"), monthly=monthly.round(2).to_dict("records"),
 sku=f.round(6).to_dict("records"), reason=reason.round(6).to_dict("records"), adgroup=adgroup,
 concentration=concentration, inventory_gap=inv_gap,
 ext=ext_summary, full_platform=full_plat.round(6).to_dict("records"), fx=fxinfo, refund_change=ref_change,
 hand=hand, stability=stability,
 action_counts=f.action.value_counts().to_dict(), lifecycle_counts=f.lifecycle.value_counts().to_dict()
)
json.dump(data,open(os.path.join(MID,"20_metrics.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2,default=str)
for name,df in [("10_平台汇总",plat_sum),("11_品类汇总",cat_sum),("12_月度汇总",monthly),("13_SKU平台评分",f),("14_退款原因",reason)]:
    df.to_csv(os.path.join(MID,name+".csv"),index=False,encoding="utf-8-sig")
print(json.dumps({"kpi_base":base_final,"kpi_ret":base_retmonth,"kpi_full":full_final,"action":data["action_counts"],"life":data["lifecycle_counts"],"ext":ext_summary["gmv"],"fx":fxinfo,"refund":ref_change},ensure_ascii=False,indent=1,default=str))
