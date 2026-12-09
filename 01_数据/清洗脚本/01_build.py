# -*- coding: utf-8 -*-
"""读取官方 5 张表 + 第三步增量，完成清洗并生成分析底表。"""
import pandas as pd, numpy as np, json, os

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
RAW = os.path.join(ROOT, "01_数据", "原始数据")
OUT = os.path.join(ROOT, "01_数据", "清洗后数据")
MID = os.path.join(ROOT, "02_分析", "中间结果")
os.makedirs(OUT, exist_ok=True); os.makedirs(MID, exist_ok=True)

# ---------- 读取 ----------
prod = pd.read_csv(os.path.join(RAW, "products.csv"), parse_dates=["launch_date"])
sales = pd.read_csv(os.path.join(RAW, "sales_daily.csv"), parse_dates=["date"])
rets = pd.read_csv(os.path.join(RAW, "returns.csv"), parse_dates=["order_date", "return_date"])
inv = pd.read_csv(os.path.join(RAW, "inventory.csv"), parse_dates=["snapshot_date"])
fx = pd.read_csv(os.path.join(RAW, "fx_rates.csv"), parse_dates=["date"])
ext = pd.read_csv(os.path.join(RAW, "sales_daily_tiktok_ext.csv"), parse_dates=["date"])
fxe = pd.read_csv(os.path.join(RAW, "fx_rates_ext.csv"), parse_dates=["date"])

raw_counts = {"products":len(prod),"sales":len(sales),"returns":len(rets),"inventory":len(inv),"fx":len(fx),"ext_sales":len(ext),"fx_ext":len(fxe)}

# ---------- 商品主数据：同款异码 ----------
prod["pid"] = prod["product_id"].replace({"P005B":"P005"})
p005 = prod[prod["product_id"].isin(["P005","P005B"])]
same_code = {
    "records": p005[["product_id","product_name","cost_cny","list_price_cny","launch_date"]].astype(str).to_dict("records"),
    "cost_equal": bool(p005.cost_cny.nunique()==1), "price_equal": bool(p005.list_price_cny.nunique()==1),
}
prod_u = prod.drop_duplicates("pid").set_index("pid")

# ---------- 汇率 ----------
fx = fx.sort_values("date")
fx["ym"] = fx["date"].dt.to_period("M")
# 月末（该币种当月最后一个有汇率日）
fx_me = fx.groupby(["ym","currency"]).tail(1)[["ym","currency","date","rate_to_cny"]].rename(columns={"date":"fx_me_date","rate_to_cny":"rate_me"})

# ---------- 销售 ----------
sales["raw_product_id"] = sales["product_id"]
sales["pid"] = sales["product_id"].replace({"P005B":"P005"})
dup_sales = int(sales.sale_id.duplicated().sum())
sales = sales.drop_duplicates("sale_id").copy()
sales["ym"] = sales["date"].dt.to_period("M")
sales = sales.merge(fx.rename(columns={"date":"fx_date","rate_to_cny":"rate"})[["fx_date","currency","rate"]],
                    left_on=["date","currency"], right_on=["fx_date","currency"], how="left").drop(columns="fx_date")
sales = sales.merge(fx_me, on=["ym","currency"], how="left")
sales["gmv_cny"] = sales.revenue_local * sales.rate
sales["gmv_me_cny"] = sales.revenue_local * sales.rate_me
sales["ad_cny"] = sales.ad_spend_local * sales.rate
sales["ad_me_cny"] = sales.ad_spend_local * sales.rate_me
sales["cogs_cny"] = sales.units * sales.pid.map(prod_u.cost_cny)
sales = sales.merge(prod_u[["category","product_name","launch_date"]], left_on="pid", right_index=True, how="left")
sales["zero_units"] = sales.units.eq(0)
sales["ad_gt_rev"] = sales.ad_spend_local > sales.revenue_local
sales["is_ext"] = False
sales["period"] = "2025-06~2026-11"

# 增量
ext["raw_product_id"] = ext["product_id"]; ext["pid"] = ext["product_id"].replace({"P005B":"P005"})
ext["ym"] = ext["date"].dt.to_period("M")
fxe["ym"] = fxe["date"].dt.to_period("M")
ext = ext.merge(fxe.rename(columns={"date":"fx_date","rate_to_cny":"rate"})[["fx_date","currency","rate"]],
                left_on=["date","currency"], right_on=["fx_date","currency"], how="left").drop(columns="fx_date")
ext = ext.merge(fx_me, on=["ym","currency"], how="left")
ext["gmv_cny"] = ext.revenue_local * ext.rate
ext["gmv_me_cny"] = ext.revenue_local * ext.rate_me
ext["ad_cny"] = ext.ad_spend_local * ext.rate
ext["ad_me_cny"] = ext.ad_spend_local * ext.rate_me
ext["cogs_cny"] = ext.units * ext.pid.map(prod_u.cost_cny)
ext = ext.merge(prod_u[["category","product_name","launch_date"]], left_on="pid", right_index=True, how="left")
ext["zero_units"] = ext.units.eq(0); ext["ad_gt_rev"] = ext.ad_spend_local > ext.revenue_local
ext["is_ext"] = True; ext["period"] = "2026-12~2027-02"
sales_all = pd.concat([sales, ext], ignore_index=True, sort=False)

# ---------- 退货 ----------
rets["raw_product_id"] = rets["product_id"]; rets["pid"] = rets["product_id"].replace({"P005B":"P005"})
reason_map = {"质量问题":"质量", "七天无理由":"不喜欢"}
rets["reason_clean"] = rets["reason"].replace(reason_map)
rets = rets.merge(sales[["sale_id","platform","pid","date","currency","unit_price_local","units","rate","ym"]],
                  on="sale_id", how="left", suffixes=("","_sale"))
rets["refund_local_est"] = rets.units * rets.unit_price_local
rets["refund_cny"] = rets.refund_local_est * rets.rate
rets["order_month"] = rets.order_date.dt.to_period("M")
rets["return_month"] = rets.return_date.dt.to_period("M")
# 同一 sale 多次退货：按销量截断，按行比例分摊
agg = rets.groupby("sale_id").agg(ret_units=("units","sum"), refund=("refund_cny","sum"), sale_units=("units_sale","first")).reset_index()
agg["factor"] = np.where(agg.ret_units > agg.sale_units, agg.sale_units/agg.ret_units, 1.0)
over = agg[agg.ret_units > agg.sale_units]
rets = rets.merge(agg[["sale_id","factor","ret_units","sale_units"]], on="sale_id", how="left")
rets["units_cap"] = rets.units * rets.factor
rets["refund_cap"] = rets.refund_cny * rets.factor
rets["over_return"] = rets.factor < 1

# ---------- 审计 ----------
audit = {
 "raw_counts": raw_counts,
 "sales_dup_sale_id": dup_sales,
 "sales_rows_after_dedup": int(len(sales)),
 "sales_date_range": [str(sales.date.min().date()), str(sales.date.max().date())],
 "platforms": sales.platform.value_counts().to_dict(),
 "currencies": sales.currency.value_counts().to_dict(),
 "zero_unit_rows": int(sales.zero_units.sum()),
 "ad_gt_rev_rows": int(sales.ad_gt_rev.sum()),
 "ad_gt_rev_share": round(float(sales.ad_gt_rev.mean()),4),
 "fx_missing_sales": int(sales.rate.isna().sum()+ext.rate.isna().sum()),
 "returns_rows": int(len(rets)), "returns_unique_sales": int(rets.sale_id.nunique()),
 "return_dup_sale_ids": int((rets.groupby('sale_id').size()>1).sum()),
 "over_return_sales": int(over.sale_id.nunique()),
 "over_return_units": round(float((over.ret_units-over.sale_units).sum()),1),
 "return_units_raw": int(rets.units.sum()), "return_units_capped": round(float(rets.units_cap.sum()),1),
 "refund_raw_cny": round(float(rets.refund_cny.sum()),2), "refund_capped_cny": round(float(rets.refund_cap.sum()),2),
 "reasons_raw": rets.reason.value_counts().to_dict(),
 "reasons_clean": rets.reason_clean.value_counts().to_dict(),
 "inventory_skus": int(inv.product_id.nunique()),
 "sales_skus_raw": int(sales.product_id.nunique()),
 "sales_skus_after_merge": int(sales.pid.nunique()),
 "missing_inventory_skus": sorted(set(sales.pid)-set(inv.product_id.replace({"P005B":"P005"}))),
 "same_code": same_code,
 "ext_rows": int(len(ext)), "ext_date_range": [str(ext.date.min().date()), str(ext.date.max().date())],
 "ext_products": int(ext.pid.nunique()), "ext_new_codes": sorted(set(ext.pid)-set(sales.pid)),
 "ext_gmv_cny": round(float(ext.gmv_cny.sum()),2),
}
json.dump(audit, open(os.path.join(MID,"00_数据审计.json"),"w",encoding="utf-8"), ensure_ascii=False, indent=2)

# ---------- 输出 ----------
cols_s = ["sale_id","date","ym","platform","raw_product_id","pid","product_name","category","currency","units","unit_price_local","revenue_local","ad_spend_local","rate","rate_me","gmv_cny","gmv_me_cny","ad_cny","ad_me_cny","cogs_cny","zero_units","ad_gt_rev","is_ext","period"]
sales_all[cols_s].to_csv(os.path.join(OUT,"sales_clean.csv"), index=False, encoding="utf-8-sig")
cols_r = ["return_id","sale_id","order_date","return_date","order_month","return_month","platform","raw_product_id","pid","reason","reason_clean","units","unit_price_local","rate","refund_local_est","refund_cny","factor","units_cap","refund_cap","over_return"]
rets[cols_r].to_csv(os.path.join(OUT,"returns_clean.csv"), index=False, encoding="utf-8-sig")
inv.to_csv(os.path.join(OUT,"inventory_clean.csv"), index=False, encoding="utf-8-sig")
prod.to_csv(os.path.join(OUT,"products_clean.csv"), index=False, encoding="utf-8-sig")
print(json.dumps(audit, ensure_ascii=False, indent=2)[:2500])
