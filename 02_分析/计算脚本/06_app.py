# -*- coding: utf-8 -*-
import json, os, math
import pandas as pd

ROOT=os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
MID=os.path.join(ROOT,"02_分析","中间结果")
OUT=os.path.join(ROOT,"03_应用"); os.makedirs(OUT,exist_ok=True)

sales=pd.read_csv(os.path.join(ROOT,"01_数据","清洗后数据","sales_clean.csv"))
rets=pd.read_csv(os.path.join(ROOT,"01_数据","清洗后数据","returns_clean.csv"))
score=pd.read_csv(os.path.join(MID,"13_SKU平台评分.csv"))

# monthly by sku-platform
s=sales.copy()
s["ym"]=s["ym"].astype(str)
g=s.groupby(["pid","platform","ym"]).agg(gmv=("gmv_cny","sum"),ad=("ad_cny","sum"),cogs=("cogs_cny","sum"),units=("units","sum"),rows=("sale_id","size")).reset_index()
r=rets.groupby(["pid","platform","order_month"]).agg(refund=("refund_cap","sum"),ret_units=("units_cap","sum")).reset_index().rename(columns={"order_month":"ym"})
g=g.merge(r,on=["pid","platform","ym"],how="left").fillna({"refund":0,"ret_units":0})
months=sorted(g.ym.unique())

rows=[]
for _,x in score.iterrows():
    key=(x.pid,x.platform)
    sub=g[(g.pid==x.pid)&(g.platform==x.platform)]
    m={}
    for _,y in sub.iterrows():
        m[y.ym]=[round(float(y.gmv),2),round(float(y.refund),2),round(float(y.ad),2),round(float(y.cogs),2),int(y.units)]
    rows.append({
        "sku":x.pid,"platform":x.platform,"category":x.category,"lifecycle":x.lifecycle,"action":x.action,
        "score":round(float(x.score),2),
        "gmv":round(float(x.gmv),2),"net":round(float(x.net),2),"refund":round(float(x.refund6),2) if "refund6" in x else 0,
        "ad":round(float(x.ad6),2),"cogs":round(float(x.cogs6),2),"units":int(x.units6),
        "margin":round(float(x.margin6)*100,2),"ad_rate":round(float(x.ad_rate6)*100,2),"refund_rate":round(float(x.refund_rate6)*100,2),
        "stock":int(x.on_hand) if not pd.isna(x.on_hand) else None,
        "stock_value":round(float(x.stock_value),2) if not pd.isna(x.stock_value) else 0,
        "inv_missing":bool(x.inv_missing),"turnover":round(float(x.turnover),2) if not pd.isna(x.turnover) else None,
        "m":m
    })

# 全期增长口径：把每行 m 汇总为默认 18 个月（base）
def sums(m, start="2025-06", end="2026-11"):
    o={"gmv":0,"refund":0,"ad":0,"cogs":0,"units":0}
    for k,v in m.items():
        if start<=k<=end:
            for i,f in enumerate(["gmv","refund","ad","cogs","units"]): o[f]+=v[i]
    return o
for row in rows:
    o=sums(row["m"])
    row.update({"gmv":round(o["gmv"],2),"refund":round(o["refund"],2),"ad":round(o["ad"],2),"cogs":round(o["cogs"],2),"units":int(o["units"])})
    net=row["gmv"]-row["refund"]
    row["net"]=round(net,2)
    row["margin"]=round((net-row["cogs"]-row["ad"])/net*100,2) if net else None
    row["ad_rate"]=round(row["ad"]/row["gmv"]*100,2) if row["gmv"] else 0
    row["refund_rate"]=round(row["refund"]/row["gmv"]*100,2) if row["gmv"] else 0

# 退货原因（订单月）
p=pd.read_csv(os.path.join(ROOT,"01_数据","清洗后数据","products_clean.csv"))[["pid","category"]]
rr=rets.merge(p,on="pid",how="left")
RET=[]
for (plat,cat,ym,reason),grp in rr.groupby(["platform","category","order_month","reason_clean"]):
    RET.append({"p":plat,"c":cat,"m":str(ym),"r":reason,"u":round(float(grp.units_cap.sum()),2),"a":round(float(grp.refund_cap.sum()),2)})

# KPI 基准（原期）
D=json.load(open(os.path.join(MID,"20_metrics.json"),encoding="utf-8"))
data={"rows":rows,"ret":RET,"months":months,
      "hand":D["hand"],"fx":D["fx"],"kpi":{k:D["kpi_base"][k] for k in ["gmv","refund","net","cogs","ad","contrib","margin","refund_rate","refund_units_rate","ad_rate","units"]},
      "audit":json.load(open(os.path.join(MID,"00_数据审计.json"),encoding="utf-8"))}

HTML=r"""<!DOCTYPE html>
<html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>跨境选品与生命周期看板 · 202471019 彭文茜</title>
<style>
:root{--navy:#1F3B45;--navy2:#2E5A66;--green:#5B8C78;--sand:#C9A227;--orange:#C98B5E;--red:#B4553F;--bg:#F4F6F5;--card:#FFFFFF;--ink:#1E2A2E;--mut:#6B7A7E;--line:#DDE5E2}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--ink);font:14px/1.55 -apple-system,"Segoe UI","Noto Sans CJK SC","Microsoft YaHei",sans-serif}
.wrap{max-width:1280px;margin:0 auto;padding:24px 22px 54px}
header{display:flex;justify-content:space-between;align-items:flex-end;border-bottom:3px solid var(--navy);padding-bottom:14px;gap:16px}
h1{margin:0;font-size:25px;letter-spacing:.4px}
.sub{color:var(--mut);font-size:12.5px;margin-top:5px;line-height:1.7}
.badge{background:#E7F0EC;color:var(--navy);padding:5px 11px;border-radius:20px;font-size:12px;white-space:nowrap}
.kpis{display:grid;grid-template-columns:repeat(5,1fr);gap:12px;margin:18px 0 14px}
.card{background:var(--card);border:1px solid var(--line);border-radius:11px;padding:13px 15px;box-shadow:0 1px 2px rgba(20,40,40,.03)}
.kpi .lab{color:var(--mut);font-size:12px}
.kpi .val{font-size:23px;font-weight:750;margin-top:2px;font-variant-numeric:tabular-nums;color:var(--navy)}
.kpi .note{font-size:11px;color:var(--mut);margin-top:2px;min-height:16px}
.warn{display:none;background:#FBF2E3;border:1px solid #E9D3A6;color:#7A5720;border-radius:9px;padding:9px 13px;font-size:12px;margin:0 0 13px}
.filters{display:flex;flex-wrap:wrap;gap:12px;background:#fff;border:1px solid var(--line);border-radius:11px;padding:12px 16px;margin-bottom:14px;align-items:flex-end}
.filters label{font-size:11.5px;color:var(--mut);display:block;margin-bottom:3px}
select{border:1px solid #C9D6D1;border-radius:7px;padding:7px 28px 7px 9px;background:#fff;font-size:12.5px;min-width:132px;color:var(--ink)}
button{border:1px solid #C9D6D1;background:#F7FAF8;color:var(--navy);border-radius:18px;padding:7px 13px;font-size:12px;cursor:pointer}
button:hover{background:#E7F0EC}
#cnt{margin-left:auto;font-size:12px;color:var(--mut);padding-bottom:7px}
.grid{display:grid;grid-template-columns:1fr 1fr;gap:14px}
.panel{background:#fff;border:1px solid var(--line);border-radius:11px;padding:14px 16px 10px;box-shadow:0 1px 2px rgba(20,40,40,.03)}
.panel h2{font-size:14px;margin:0;color:var(--navy)}
.panel .hint{font-size:11px;color:var(--mut);margin:3px 0 4px;min-height:15px}
svg{width:100%;height:auto;display:block;overflow:visible}
.tbl-wrap{background:#fff;border:1px solid var(--line);border-radius:11px;margin-top:14px;overflow:auto;max-height:470px}
table{border-collapse:collapse;width:100%;font-size:12px}
th{position:sticky;top:0;background:#EAF1EE;color:var(--navy);text-align:left;padding:8px 9px;font-weight:650;white-space:nowrap;z-index:2;border-bottom:1px solid var(--line)}
td{padding:7px 9px;border-top:1px solid #EEF3F0;white-space:nowrap}
tr:hover td{background:#FAFCFB}
.num{text-align:right;font-variant-numeric:tabular-nums}
.tag{display:inline-block;padding:1px 8px;border-radius:11px;font-size:10.5px}
.a-加推{background:#E2F0E7;color:#2F6B45}.a-维持{background:#E6EEF1;color:#2F5D66}
.a-观察{background:#FBF1DE;color:#8A5A2B}.a-淘汰{background:#F6E4E1;color:#8C3A32}
.legend{font-size:10.5px;color:var(--mut);display:flex;gap:12px;flex-wrap:wrap;margin:2px 0 0}
.dot{display:inline-block;width:8px;height:8px;border-radius:50%;margin-right:4px}
.qa{background:#fff;border:1px solid var(--line);border-radius:11px;margin-top:14px;padding:14px 16px}
.qa h2{font-size:14px;margin:0;color:var(--navy)}
.btns{display:flex;flex-wrap:wrap;gap:8px;margin:9px 0 2px}
#ans{background:#F7FAF8;border-left:3px solid var(--sand);padding:10px 12px;font-size:12.5px;min-height:42px;margin-top:8px;white-space:pre-wrap;line-height:1.7}
footer{color:var(--mut);font-size:11px;margin-top:18px;line-height:1.8}
@media(max-width:980px){.kpis{grid-template-columns:repeat(2,1fr)}.grid{grid-template-columns:1fr}}
</style></head>
<body><div class="wrap">
<header><div><h1>跨境选品与商品生命周期看板</h1>
<div class="sub">官方发放数据 · Amazon-US / Shopee-SG / TikTokShop-UK · 2025-06—2026-11（TikTok 延展至 2027-02）<br>粒度：SKU × 平台（180 行）· 口径：订单日汇率、退款归原订单月、退货按 sale 截断</div></div>
<div class="badge">彭文茜 · 202471019 · 题目G</div></header>

<section class="kpis">
<div class="card kpi"><div class="lab">筛选后 GMV</div><div class="val" id="k1">—</div><div class="note" id="n1">万元 · 未扣退款</div></div>
<div class="card kpi"><div class="lab">净贡献（扣商品成本与广告）</div><div class="val" id="k2">—</div><div class="note" id="n2">万元 · 未扣佣金/履约</div></div>
<div class="card kpi"><div class="lab">净贡献率</div><div class="val" id="k3">—</div><div class="note">净贡献 ÷ 净 GMV</div></div>
<div class="card kpi"><div class="lab">退款率（金额）</div><div class="val" id="k4">—</div><div class="note" id="n4">退款 ÷ GMV</div></div>
<div class="card kpi"><div class="lab">期末在手库存</div><div class="val" id="k5">—</div><div class="note" id="n5">万元 · 按成本</div></div>
</section>

<div class="warn" id="warn"></div>
<section class="filters">
<div><label>平台</label><select id="f-p"></select></div>
<div><label>品类</label><select id="f-c"></select></div>
<div><label>时间</label><select id="f-t"></select></div>
<div><label>生命周期</label><select id="f-l"></select></div>
<div><label>动作</label><select id="f-a"></select></div>
<button id="reset">重置</button>
<div id="cnt"></div>
</section>

<section class="grid">
<div class="panel"><h2>平台：规模与利润错位</h2><p class="hint">柱=GMV（万元，左轴）；点=净贡献率（%，右轴）</p><div id="c1"></div></div>
<div class="panel"><h2>品类：谁在贡献利润</h2><p class="hint">柱=GMV（万元，左轴）；点=净贡献率（%，右轴）</p><div id="c2"></div></div>
<div class="panel"><h2>月度走势：GMV 与净贡献率</h2><p class="hint">柱=GMV（万元）；线=净贡献率（%）；悬停可看退款与广告</p><div id="c3"></div></div>
<div class="panel"><h2>生命周期 × 处置动作</h2><p class="hint">堆叠=SKU-平台数；上方数字=该组 GMV（万元）</p><div class="legend" id="lg4"></div><div id="c4"></div></div>
<div class="panel"><h2>广告强度与净贡献率</h2><p class="hint">每点=SKU×平台；点大小=GMV；虚线=广告占比 12%</p><div class="legend" id="lg5"></div><div id="c5"></div></div>
<div class="panel"><h2>退款原因结构</h2><p class="hint">按订单月归集、按 sale 截断；标签为件数占比</p><div id="c6"></div></div>
</section>

<section class="tbl-wrap"><table id="tbl"><thead><tr>
<th>SKU</th><th>平台</th><th>品类</th><th>生命周期</th><th class="num">GMV(万)</th><th class="num">净贡献率</th><th class="num">广告占比</th><th class="num">退款率</th><th class="num">评分</th><th>动作</th><th class="num">在手库存</th>
</tr></thead><tbody></tbody></table></section>

<section class="qa"><h2>按当前筛选快速回答</h2>
<div class="btns"><button data-q="top">加推候选 Top 5</button><button data-q="bad">广告 >12% 且净贡献率 <40%</button><button data-q="inv">库存缺失或为 0</button><button data-q="why">这个筛选能说明什么？</button></div>
<div id="ans">选择一个问题，答案按当前筛选范围实时计算。</div></section>

<footer>数据来源：课程发放包题目G（products / sales_daily / returns / inventory / fx_rates + 2026-12—2027-02 增量）。本页为离线单文件，不依赖网络。<br>方法：贡献=净GMV−商品成本（按售出件数）−广告费；未扣平台佣金与履约，因此是“贡献毛利”而非净利润。库存仅 P001—P040 有月末快照，无快照 SKU 标注“缺失”，不估算。</footer>
</div>
<script>
const DATA=__DATA__;
const F={p:'全部',c:'全部',t:'base',l:'全部',a:'全部'};
const T={
 base:{label:'原期 18 个月',s:'2025-06',e:'2026-11'},
 h2:{label:'2025 下半年',s:'2025-07',e:'2025-12'},
 h1:{label:'2026 上半年',s:'2026-01',e:'2026-06'},
 h2b:{label:'2026 下半年（至 11 月）',s:'2026-07',e:'2026-11'},
 sep:{label:'2025-09（手算切片）',s:'2025-09',e:'2025-09'},
 all:{label:'全部 21 个月',s:'2025-06',e:'2027-02'},
 ext:{label:'TikTok 延展期',s:'2026-12',e:'2027-02'}
};
const uniq=k=>['全部',...Array.from(new Set(DATA.rows.map(x=>x[k])))];
function fill(id,k,arr){const s=document.getElementById(id);s.innerHTML=arr.map(v=>`<option value="${v}">${v}</option>`).join('');s.onchange=()=>{F[k]=s.value;render();};}
function init(){
 fill('f-p','p',uniq('platform'));fill('f-c','c',uniq('category'));
 const ts=document.getElementById('f-t');ts.innerHTML=Object.entries(T).map(([k,v])=>`<option value="${k}">${v.label}</option>`).join('');ts.value='base';ts.onchange=()=>{F.t=ts.value;render();};
 fill('f-l','l',uniq('lifecycle'));fill('f-a','a',uniq('action'));
 document.getElementById('reset').onclick=()=>{F.p=F.c=F.l=F.a='全部';F.t='base';document.querySelectorAll('select').forEach(s=>s.selectedIndex=0);document.getElementById('f-t').value='base';render();};
 document.querySelectorAll('.btns button').forEach(b=>b.onclick=()=>answer(b.dataset.q));
}
const rowsSel=()=>{const t=T[F.t];return DATA.rows.filter(x=>(F.p==='全部'||x.platform===F.p)&&(F.c==='全部'||x.category===F.c)&&(F.l==='全部'||x.lifecycle===F.l)&&(F.a==='全部'||x.action===F.a));};
function period(x){const t=T[F.t];let g=0,rf=0,ad=0,cg=0,u=0;for(const k in x.m){if(k>=t.s&&k<=t.e){const v=x.m[k];g+=v[0];rf+=v[1];ad+=v[2];cg+=v[3];u+=v[4];}}return {gmv:g,refund:rf,ad:ad,cogs:cg,units:u,net:g-rf,contrib:g-rf-cg-ad};}
function agg(rows){let o={gmv:0,refund:0,ad:0,cogs:0,units:0,net:0,contrib:0};rows.forEach(x=>{const p=period(x);for(const k in o)o[k]+=p[k];});return o;}
const fmt=(v,d=1)=>Number(v||0).toLocaleString('zh-CN',{minimumFractionDigits:d,maximumFractionDigits:d});
const pct=v=>fmt(v,1)+'%';
function render(){
 const rows=rowsSel(),a=agg(rows);
 document.getElementById('k1').textContent=fmt(a.gmv/1e4);
 document.getElementById('k2').textContent=fmt(a.contrib/1e4);
 document.getElementById('k3').textContent=a.net?pct(a.contrib/a.net*100):'—';
 document.getElementById('k4').textContent=a.gmv?pct(a.refund/a.gmv*100):'—';
 const inv=new Map();rows.forEach(x=>{if(!x.inv_missing&&x.stock!=null&&!inv.has(x.sku))inv.set(x.sku,x.stock_value||0);});
 const invv=Array.from(inv.values()).reduce((s,v)=>s+v,0);
 document.getElementById('k5').textContent=fmt(invv/1e4);
 document.getElementById('n5').textContent=`有快照 ${inv.size} 个 SKU；其余缺失`;
 document.getElementById('n1').textContent=`万元 · ${T[F.t].label}`;
 document.getElementById('n2').textContent='万元 · 未扣佣金/履约';
 document.getElementById('n4').textContent=F.t==='ext'?'延展期无退货数据，偏低':'退款 ÷ GMV';
 document.getElementById('cnt').textContent=`当前 ${rows.length} 个 SKU-平台行`;
 const warn=document.getElementById('warn');
 if(F.t==='ext'||F.t==='all'){
   warn.style.display='block';
   warn.innerHTML='<b>覆盖提醒：</b>2026-12—2027-02 只有 TikTokShop-UK 有销售数据，Amazon-US / Shopee-SG 为 0。此时平台份额与“全部 21 个月”对比是覆盖假象，不能当作真实份额变化；应使用“原期 18 个月”同口径比较。';
 }else if(F.t==='sep'){warn.style.display='block';warn.innerHTML='<b>切片提醒：</b>2025-09 仅用于复现 P003 / Amazon-US 手算：GMV 41,359.75 元、广告占比 10.52%、退款率 2.013%（件数）。';}
 else warn.style.display='none';
 drawPlat(rows);drawCat(rows);drawMon(rows);drawLife(rows);drawScatter(rows);drawRet(rows);table(rows);
}
function svg(w,h){const s=document.createElementNS('http://www.w3.org/2000/svg','svg');s.setAttribute('viewBox',`0 0 ${w} ${h}`);return s;}
function el(n,at,txt){const e=document.createElementNS('http://www.w3.org/2000/svg',n);for(const k in at)e.setAttribute(k,at[k]);if(txt!=null)e.textContent=txt;return e;}
function frame(s,w,h,pad){s.appendChild(el('line',{x1:pad,y1:h-pad,x2:w-10,y2:h-pad,stroke:'#CBD8D3','stroke-width':1}));s.appendChild(el('line',{x1:pad,y1:10,x2:pad,y2:h-pad,stroke:'#CBD8D3','stroke-width':1}));}
function gridY(s,w,h,pad,max,steps=4){for(let i=0;i<=steps;i++){const y=h-pad-(h-pad-20)*i/steps;s.appendChild(el('line',{x1:pad,y1:y,x2:w-10,y2:y,stroke:'#EDF2EF','stroke-width':1}));s.appendChild(el('text',{x:pad-6,y:y+3,'font-size':8,fill:'#7A8A8E','text-anchor':'end'},fmt(max*i/steps,0)));}}
function groupedBar(id,rows,keyFn,labelFn,colorMap){
 const box=document.getElementById(id);box.innerHTML='';const w=560,h=252,pad=42;const s=svg(w,h);
 const g={};rows.forEach(x=>{const k=keyFn(x);g[k]=g[k]||{gmv:0,net:0,refund:0,ad:0,cogs:0};const p=period(x);g[k].gmv+=p.gmv;g[k].net+=p.net;g[k].ad+=p.ad;g[k].refund+=p.refund;g[k].cogs+=p.cogs;});
 const arr=Object.entries(g).sort((a,b)=>b[1].gmv-a[1].gmv);if(!arr.length){box.innerHTML='<p style="color:#6B7A7E;font-size:12px">当前筛选无数据</p>';return;}
 const max=Math.max(...arr.map(x=>x[1].gmv))/1e4*1.18||1;gridY(s,w,h,pad,max);
 const step=(w-pad-24)/arr.length,bw=Math.min(52,step*.5);
 arr.forEach(([k,v],i)=>{const x=pad+i*step+step/2-bw/2;const bh=(v.gmv/1e4/max)*(h-pad-24);const y=h-pad-bh;
  s.appendChild(el('rect',{x,y,width:bw,height:Math.max(bh,1),fill:colorMap[k]||'#5B8C78',rx:2,opacity:.9}));
  s.appendChild(el('text',{x:x+bw/2,y:y-4,'font-size':8,fill:'#34464B','text-anchor':'middle'},fmt(v.gmv/1e4)));
  s.appendChild(el('text',{x:x+bw/2,y:h-pad+15,'font-size':8.5,fill:'#34464B','text-anchor':'middle'},labelFn(k)));
  const m=v.net?(v.net-v.cogs-v.ad)/v.net*100:0;const yy=h-pad-(m/100)*(h-pad-24); // right axis 0-100%
  s.appendChild(el('circle',{cx:x+bw/2,cy:yy,r:3.2,fill:'#B4553F'}));
  s.appendChild(el('text',{x:x+bw/2,y:yy-7,'font-size':7.5,fill:'#B4553F','text-anchor':'middle'},fmt(m,1)+'%'));});
 s.appendChild(el('text',{x:w-8,y:14,'font-size':8,fill:'#B4553F','text-anchor':'end'},'净贡献率（右轴 0—100%）'));
 box.appendChild(s);}
function drawPlat(rows){groupedBar('c1',rows,x=>x.platform,k=>k,{'Amazon-US':'#3D6E8F','Shopee-SG':'#5B8C78','TikTokShop-UK':'#C98B5E'});}

function drawCat(rows){groupedBar('c2',rows,x=>x.category,k=>k,{});}

function drawMon(rows){
 const box=document.getElementById('c3');box.innerHTML='';const w=560,h=255,pad=42;const s=svg(w,h);const t=T[F.t];const ms=DATA.months.filter(m=>m>=t.s&&m<=t.e);
 if(!ms.length){box.innerHTML='<p style="color:#6B7A7E;font-size:12px">当前筛选无数据</p>';return;}
 const g={};ms.forEach(m=>g[m]={gmv:0,refund:0,ad:0,cogs:0,net:0});
 rows.forEach(x=>{for(const m of ms){if(x.m[m]){const v=x.m[m];g[m].gmv+=v[0];g[m].refund+=v[1];g[m].ad+=v[2];g[m].cogs+=v[3];g[m].net+=v[0]-v[1];}}});
 const vals=ms.map(m=>g[m].gmv/1e4);const max=Math.max(...vals)*1.2||1;gridY(s,w,h,pad,max);
 const step=(w-pad-18)/ms.length,bw=Math.max(4,step*.55);
 ms.forEach((m,i)=>{const v=g[m];const x=pad+i*step+step/2-bw/2;const bh=(v.gmv/1e4/max)*(h-pad-24);const y=h-pad-bh;
  s.appendChild(el('rect',{x,y,width:bw,height:Math.max(bh,1),fill:'#3D6E8F',opacity:.85,rx:1}));
  if(ms.length<=6||i%2===0)s.appendChild(el('text',{x:x+bw/2,y:h-pad+13,'font-size':7,fill:'#6B7A7E','text-anchor':'middle',transform:`rotate(-35 ${x+bw/2} ${h-pad+13})`},m.slice(2)));
  s.appendChild(el('title',{},`${m}\nGMV ${fmt(v.gmv/1e4,2)} 万\n退款 ${fmt(v.refund/1e4,2)} 万\n广告 ${fmt(v.ad/1e4,2)} 万`));});
 const pts=ms.map((m,i)=>{const v=g[m];const r=v.net?(v.net-v.cogs-v.ad)/v.net*100:0;return [pad+i*step+step/2,h-pad-(r/100)*(h-pad-24)];});
 s.appendChild(el('polyline',{points:pts.map(p=>p.join(',')).join(' '),fill:'none',stroke:'#C98B5E','stroke-width':1.6}));
 pts.forEach(p=>s.appendChild(el('circle',{cx:p[0],cy:p[1],r:2.2,fill:'#C98B5E'})));
 s.appendChild(el('text',{x:w-8,y:14,'font-size':8,fill:'#C98B5E','text-anchor':'end'},'净贡献率（右轴 0—100%）'));
 box.appendChild(s);}

function drawLife(rows){
 const box=document.getElementById('c4');box.innerHTML='';const w=560,h=250,pad=42;const s=svg(w,h);
 const life=['成长','衰退','长尾','成熟','导入'];const acts=['加推','维持','观察','淘汰'];const colors={'加推':'#5B8C78','维持':'#3D6E8F','观察':'#C9A227','淘汰':'#B4553F'};
 const g={};life.forEach(l=>g[l]={});acts.forEach(a=>life.forEach(l=>g[l][a]=0));
 let total=0;rows.forEach(x=>{if(g[x.lifecycle]&&g[x.lifecycle][x.action]!=null){g[x.lifecycle][x.action]++;total++;}});
 const counts=life.map(l=>acts.reduce((s,a)=>s+g[l][a],0));const max=Math.max(...counts,1)*1.2||1;gridY(s,w,h,pad,max);
 const step=(w-pad-24)/life.length,bw=Math.min(48,step*.55);
 life.forEach((l,i)=>{let base=0;const x=pad+i*step+step/2-bw/2;acts.forEach(a=>{const v=g[l][a];if(!v)return;const bh=v/max*(h-pad-24);const y=h-pad-base-bh;s.appendChild(el('rect',{x,y,width:bw,height:bh,fill:colors[a],opacity:.9,rx:1}));base+=bh;});
  s.appendChild(el('text',{x:x+bw/2,y:h-pad+15,'font-size':9,fill:'#34464B','text-anchor':'middle'},l));
  s.appendChild(el('text',{x:x+bw/2,y:h-pad-base-6,'font-size':8,fill:'#34464B','text-anchor':'middle'},counts[i]+' 个'));
  const gm=rows.filter(x=>x.lifecycle===l).reduce((z,x)=>z+period(x).gmv,0)/1e4;
  s.appendChild(el('text',{x:x+bw/2,y:h-pad-base-19,'font-size':7.5,fill:'#6B7A7E','text-anchor':'middle'},fmt(gm)+' 万'));});
 document.getElementById('lg4').innerHTML=acts.map(a=>`<span><i class="dot" style="background:${colors[a]}"></i>${a}</span>`).join('');
 box.appendChild(s);}

function drawScatter(rows){
 const box=document.getElementById('c5');box.innerHTML='';const w=560,h=270,pad=44;const s=svg(w,h);
 const pts=rows.map(x=>{const p=period(x);const net=p.net;const m=net?(net-p.cogs-p.ad)/net*100:0;const ar=p.gmv?p.ad/p.gmv*100:0;return {x:Math.min(ar,40),y:Math.max(0,Math.min(75,m)),r:Math.max(2.5,Math.min(11,Math.sqrt(p.gmv/12000))),a:x.action,gmv:p.gmv};});
 const xmax=40,ymax=75;const X=v=>pad+v/xmax*(w-pad-16),Y=v=>h-pad-v/ymax*(h-pad-24);
 for(let i=0;i<=4;i++){const y=Y(ymax*i/4);s.appendChild(el('line',{x1:pad,y1:y,x2:w-16,y2:y,stroke:'#EDF2EF'}));s.appendChild(el('text',{x:pad-6,y:y+3,'font-size':8,fill:'#7A8A8E','text-anchor':'end'},fmt(ymax*i/4,0)));}
 for(let i=0;i<=4;i++){const x=X(xmax*i/4);s.appendChild(el('line',{x1:x,y1:10,x2:x,y2:h-pad,stroke:'#F4F7F5'}));s.appendChild(el('text',{x:x,y:h-pad+14,'font-size':7.5,fill:'#7A8A8E','text-anchor':'middle'},fmt(xmax*i/4,0)));}
 s.appendChild(el('line',{x1:X(12),y1:10,x2:X(12),y2:h-pad,stroke:'#B4553F','stroke-dasharray':'4 3'}));s.appendChild(el('text',{x:X(12)+4,y:18,'font-size':7.5,fill:'#B4553F'},'广告 12%'));
 const colors={'加推':'#5B8C78','维持':'#3D6E8F','观察':'#C9A227','淘汰':'#B4553F'};
 pts.forEach(p=>{s.appendChild(el('circle',{cx:X(p.x),cy:Y(p.y),r:p.r,fill:colors[p.a]||'#8A8F98',opacity:.55,stroke:'#fff','stroke-width':.5}));});
 s.appendChild(el('text',{x:w-16,y:h-6,'font-size':8,fill:'#6B7A7E','text-anchor':'end'},'广告费 / GMV（%）'));
 s.appendChild(el('text',{x:10,y:18,'font-size':8,fill:'#6B7A7E'},'净贡献率（%）'));
 document.getElementById('lg5').innerHTML=Object.entries(colors).map(([a,c])=>`<span><i class="dot" style="background:${c}"></i>${a}</span>`).join('');
 box.appendChild(s);}

function drawRet(rows){
 const box=document.getElementById('c6');box.innerHTML='';const w=560,h=255,pad=46;const s=svg(w,h);
 const t=T[F.t];const g={};rows.forEach(x=>{DATA.ret.filter(r=>r.p===x.platform&&r.c===x.category&&r.m>=t.s&&r.m<=t.e).forEach(r=>{g[r.r]=g[r.r]||{u:0,a:0};g[r.r].u+=r.u;g[r.r].a+=r.a;});});
 const arr=Object.entries(g).sort((a,b)=>b[1].u-a[1].u);const total=arr.reduce((z,x)=>z+x[1].u,0);
 if(!arr.length){box.innerHTML='<p style="color:#6B7A7E;font-size:12px">当前时间窗无退货记录（延展期未接入退货）</p>';return;}
 const max=Math.max(...arr.map(x=>x[1].u))*1.25||1;const step=(h-pad-16)/arr.length;const bw=(w-pad-18)*.52;
 arr.forEach(([k,v],i)=>{const y=10+i*step+step/2-6;const len=v.u/max*bw;
  s.appendChild(el('rect',{x:pad,y,width:Math.max(len,2),height:12,fill:'#C98B5E',opacity:.9,rx:2}));
  s.appendChild(el('text',{x:pad-6,y:y+9,'font-size':8.5,fill:'#34464B','text-anchor':'end'},k));
  s.appendChild(el('text',{x:pad+len+4,y:y+9,'font-size':7.8,fill:'#6B7A7E'},`${fmt(v.u)} 件 · ${fmt(v.u/total*100)}%`));});
 s.appendChild(el('text',{x:w-18,y:h-4,'font-size':7.5,fill:'#6B7A7E','text-anchor':'end'},'件数（截断后）'));
 box.appendChild(s);}

function table(rows){
 const tb=document.querySelector('#tbl tbody');const arr=rows.map(x=>{const p=period(x);const net=p.net;const m=net?(net-p.cogs-p.ad)/net*100:0;return {...x,p,margin2:m};}).sort((a,b)=>b.score-a.score);
 tb.innerHTML=arr.map(x=>`<tr><td>${x.sku}</td><td>${x.platform}</td><td>${x.category}</td><td>${x.lifecycle}</td><td class="num">${fmt(x.p.gmv/1e4,2)}</td><td class="num">${x.p.net?pct(x.margin2):'—'}</td><td class="num">${pct(x.p.gmv?x.p.ad/x.p.gmv*100:0)}</td><td class="num">${pct(x.p.gmv?x.p.refund/x.p.gmv*100:0)}</td><td class="num">${fmt(x.score,1)}</td><td><span class="tag a-${x.action}">${x.action}</span></td><td class="num">${x.inv_missing?'缺失':x.stock}</td></tr>`).join('');
 document.getElementById('cnt').textContent=`当前 ${rows.length} 个 SKU-平台行 · 表内按评分降序`;
}
function answer(q){
 const rows=rowsSel();const a=agg(rows);let txt='';
 if(q==='top'){const arr=rows.filter(x=>x.action==='加推').sort((a,b)=>b.score-a.score).slice(0,5);txt=arr.length?arr.map((x,i)=>`${i+1}. ${x.sku} / ${x.platform}（${x.category}，${x.lifecycle}）评分 ${fmt(x.score,1)}，近 6 月净贡献率 ${pct(x.margin)}，广告占比 ${pct(x.ad_rate)}，建议：${x.action}`).join('\n'):'当前筛选没有“加推”对象。';}
 else if(q==='bad'){const arr=rows.filter(x=>x.ad_rate>12&&x.margin<40).sort((a,b)=>a.margin-b.margin);txt=arr.length?`共 ${arr.length} 个 SKU-平台同时满足“广告占比 >12% 且近 6 月净贡献率 <40%”，优先降预算/停投：\n`+arr.slice(0,8).map(x=>`· ${x.sku}/${x.platform}：广告 ${pct(x.ad_rate)}，净贡献率 ${pct(x.margin)}，GMV ${fmt(x.gmv/1e4)} 万`).join('\n'):'当前筛选没有同时满足两个条件的对象。';}
 else if(q==='inv'){const miss=rows.filter(x=>x.inv_missing);const zero=rows.filter(x=>!x.inv_missing&&x.stock===0);txt=`库存缺失 ${miss.length} 行（${Array.from(new Set(miss.map(x=>x.sku))).length} 个 SKU），在手为 0 的 ${zero.length} 行。\n缺失 SKU 的 GMV 占当前筛选 ${fmt(miss.reduce((s,x)=>s+period(x).gmv,0)/(a.gmv||1)*100)}%；库存只覆盖 P001—P040，不能用均值补。\n`+(zero.length?'在手为 0：'+zero.map(x=>`${x.sku}/${x.platform}`).join('、'):'当前筛选无在手为 0 的行。');}
 else {txt=`当前筛选 ${rows.length} 行：GMV ${fmt(a.gmv/1e4)} 万，净贡献 ${fmt(a.contrib/1e4)} 万，净贡献率 ${a.net?pct(a.contrib/a.net*100):'—'}，广告占比 ${a.gmv?pct(a.ad/a.gmv*100):'—'}，退款率 ${a.gmv?pct(a.refund/a.gmv*100):'—'}。\n注意：这是贡献毛利，未扣平台佣金与履约；若要比较平台真实利润，还需补这两项成本。`;}
 document.getElementById('ans').textContent=txt;
}
init();render();
</script></body></html>"""
html=HTML.replace("__DATA__",json.dumps(data,ensure_ascii=False,separators=(",",":")))
out=os.path.join(OUT,"跨境选品与生命周期看板.html")
open(out,"w",encoding="utf-8").write(html)
print(out, len(html))
print("rows",len(rows),"ret",len(RET),"months",len(months))
