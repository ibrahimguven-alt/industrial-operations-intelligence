"""Reproducible UCI analysis. No Excel authoring occurs in this module."""
from pathlib import Path
import json, hashlib, gzip
import numpy as np
import pandas as pd
from scipy.optimize import milp, Bounds, LinearConstraint

ROOT=Path(__file__).resolve().parents[1]; DATA=ROOT/'data'; OUT=ROOT/'outputs'
OUT.mkdir(exist_ok=True)
raw=pd.read_excel(DATA/'Online Retail.xlsx',engine='openpyxl')
print('Loaded original UCI source',flush=True)
assert len(raw)==541909
raw.insert(0,'SourceRow',np.arange(2,len(raw)+2))
duplicate=raw.drop(columns='SourceRow').duplicated()
df=raw.copy()
for col in ['InvoiceNo','StockCode','Country']:
    df[col]=df[col].astype('string').str.strip().str.upper()
df['Description']=df.Description.astype('string').str.strip()
df['IsCancellation']=df.InvoiceNo.str.startswith('C').fillna(False)
df['IsStockItem']=df.StockCode.str.fullmatch(r'\d{5}[A-Z]{0,2}').fillna(False)
df['ExactDuplicate']=duplicate
df['MissingCustomer']=df.CustomerID.isna()
df['MissingDescription']=df.Description.isna()
df['ExtremeQuantity']=df.Quantity.abs()>10000
df['AuditStatus']=np.select([duplicate,df.UnitPrice.le(0),df.Quantity.eq(0),df.IsCancellation & df.Quantity.gt(0)],['exact_duplicate','nonpositive_price','zero_quantity','cancellation_positive_quantity'],default='accepted')
df['RevenueGBP']=df.Quantity*df.UnitPrice
df['Movement']=np.where(df.Quantity.gt(0),'sale','return_or_credit')
df.to_csv(DATA/'transactions_audited.csv.gz',index=False,compression={'method':'gzip','compresslevel':1})
print('Wrote complete row-level audit',flush=True)
clean=df[df.AuditStatus.eq('accepted')].copy()
clean['GrossGBP']=clean.RevenueGBP.clip(lower=0)
clean['ReturnsGBP']=-clean.RevenueGBP.clip(upper=0)
clean['Month']=clean.InvoiceDate.dt.strftime('%Y-%m')
months=sorted(clean.Month.unique())
sale=clean[clean.Quantity.gt(0)]
monthly=clean.groupby('Month').agg(GrossGBP=('GrossGBP','sum'),ReturnsGBP=('ReturnsGBP','sum'),NetGBP=('RevenueGBP','sum'))
monthly['Orders']=sale.groupby('Month').InvoiceNo.nunique()
assert sale.groupby('InvoiceNo').Month.nunique().max()==1
country=clean.groupby('Country').agg(GrossGBP=('GrossGBP','sum'),ReturnsGBP=('ReturnsGBP','sum'),NetGBP=('RevenueGBP','sum')).sort_values('NetGBP',ascending=False)
summary=clean.groupby('StockCode').agg(GrossGBP=('GrossGBP','sum'),ReturnsGBP=('ReturnsGBP','sum'),NetGBP=('RevenueGBP','sum'))
desc=clean.dropna(subset=['Description']).groupby('StockCode').Description.agg(lambda x:x.value_counts().index[0])
summary['Description']=desc.reindex(summary.index).fillna('Unknown description')
summary['StockItem']=summary.index.to_series().str.fullmatch(r'\d{5}[A-Z]{0,2}').astype(int)
summary=summary.sort_values('GrossGBP',ascending=False)
by_month=clean.groupby(['StockCode','Month']).RevenueGBP.sum().unstack(fill_value=0).reindex(index=summary.index,columns=months,fill_value=0)

# Planning uses complete 52 weeks. Financial reporting retains extreme valid lines.
start=pd.Timestamp('2010-12-06'); end=pd.Timestamp('2011-12-05')
plan=sale[sale.IsStockItem & ~sale.ExtremeQuantity & sale.InvoiceDate.ge(start) & sale.InvoiceDate.lt(end)].copy()
plan['Day']=plan.InvoiceDate.dt.normalize()
days=pd.date_range(start,end-pd.Timedelta(days=1),freq='D')
daily=plan.groupby(['StockCode','Day']).Quantity.sum().unstack(fill_value=0).reindex(columns=days,fill_value=0)
weekly=daily.T.groupby(np.arange(len(days))//7).sum().T
stats=pd.DataFrame(index=summary.index)
stats['PlanGrossGBP']=plan.groupby('StockCode').GrossGBP.sum().reindex(stats.index,fill_value=0)
stats['WeeklyMean']=weekly.mean(axis=1).reindex(stats.index,fill_value=0)
stats['WeeklyStd']=weekly.std(axis=1,ddof=1).reindex(stats.index,fill_value=0)
stats['PlanUnits']=daily.sum(axis=1).reindex(stats.index,fill_value=0)
stats['PriceGBP']=(stats.PlanGrossGBP/stats.PlanUnits.replace(0,np.nan)).fillna(0)
stats['ZeroWeekShare']=weekly.eq(0).mean(axis=1).reindex(stats.index,fill_value=1)
abc_order=stats[stats.PlanGrossGBP.gt(0)].sort_values('PlanGrossGBP',ascending=False).index.tolist()
abc_order+=stats[stats.PlanGrossGBP.eq(0)].index.tolist()
stats=stats.reindex(abc_order)
prior=(stats.PlanGrossGBP.cumsum()-stats.PlanGrossGBP)/stats.PlanGrossGBP.sum()
stats['ABC']=np.select([stats.PlanGrossGBP.eq(0),prior.lt(.8),prior.lt(.95)],['N','A','B'],default='C')
cv=stats.WeeklyStd/stats.WeeklyMean.replace(0,np.nan)
stats['XYZ']=np.select([stats.WeeklyMean.eq(0),cv.le(.5),cv.le(1)],['N','X','Y'],default='Z')
stats['Class']=stats.ABC+stats.XYZ

# SKU eligibility and selection only use training data (first 224 days).
train_end=days[224]
train=plan[plan.Day.lt(train_end)]
train_value=train.groupby('StockCode').GrossGBP.sum().sort_values(ascending=False)
eligible=daily.iloc[:,:224].gt(0).sum(axis=1).ge(90)
codes=[c for c in train_value.index if eligible.get(c,False)][:30]
assert len(codes)==30

def predictions(y):
    p={}
    for k in [7,28]:
        p['MA'+str(k)]=np.array([np.mean(y[max(0,t-k):t]) if t else y[0] for t in range(len(y))])
    p['SeasonalNaive7']=np.array([y[t-7] if t>=7 else (np.mean(y[:t]) if t else y[0]) for t in range(len(y))])
    for alpha in [.1,.3,.5]:
        level=float(y[0]); a=[]
        for value in y: a.append(level); level=alpha*value+(1-alpha)*level
        p['SES'+str(alpha)]=np.array(a)
    # Croston SBA with initialization at first nonzero, no future observation.
    q=0.; a=1.; gap=1; arr=[]; initialized=False
    for value in y:
        arr.append(.95*q/a if initialized else 0.)
        if value>0:
            if not initialized: q=float(value);a=float(gap);initialized=True
            else: q=.1*value+.9*q;a=.1*gap+.9*a
            gap=1
        else: gap+=1
    p['CrostonSBA']=np.array(arr)
    return p

def metric(y,p):
    e=y-p
    return [float(np.mean(abs(e))),float(np.sqrt(np.mean(e*e))),float(abs(e).sum()/y.sum()) if y.sum() else None]

forecast=[]; metric_rows=[]; pred_rows=[]; selected_daily=[]
for code in codes:
    y=daily.loc[code].to_numpy(float); ps=predictions(y)
    best=min(ps,key=lambda m:metric(y[224:280],ps[m][224:280])[0])
    for m,p in ps.items():
        metric_rows.append([code,m,*metric(y[224:280],p[224:280]),*metric(y[280:],p[280:])])
        pred_rows.extend([[code,days[t].date().isoformat(),m,float(y[t]),float(p[t]),'validation' if t<280 else 'test'] for t in range(224,364)])
    if best.startswith('MA'): future=np.mean(y[-int(best[2:]):])
    elif best.startswith('SES'):
        alpha=float(best[3:]);future=alpha*y[-1]+(1-alpha)*ps[best][-1]
    elif best=='SeasonalNaive7': future=np.mean(y[-7:])
    else: future=ps[best][-1] # documented approximation for Croston last update
    # Correct Croston final state using an appended dummy observation.
    if best=='CrostonSBA': future=predictions(np.append(y,0))['CrostonSBA'][-1]
    forecast.append([code,summary.loc[code,'Description'],best,*metric(y[280:],ps[best][280:]),float(future),float(np.std(y,ddof=1)),float(np.mean(y)),float(np.sum(y)),float(stats.loc[code,'PriceGBP'])])
    selected_daily.append(y.tolist())
pd.DataFrame(metric_rows,columns=['StockCode','Method','ValidationMAE','ValidationRMSE','ValidationWAPE','TestMAE','TestRMSE','TestWAPE']).to_csv(OUT/'forecast_metrics.csv',index=False)
pd.DataFrame(pred_rows,columns=['StockCode','Date','Method','Actual','Prediction','Split']).to_csv(DATA/'forecast_backtest.csv.gz',index=False,compression={'method':'gzip','compresslevel':1})
print('Completed temporal backtests',flush=True)

# Two-period lost-sales MIP: 30 orders + 60 ending inventories + 60 lost-sales variables.
f=np.array([r[6] for r in forecast]); price=np.array([r[10] for r in forecast]); cost=price*.55
base_demand=np.maximum(1,np.floor(f*14+.5))
initial=np.floor(f*7+.5)
volume=np.array([.002+.001*(i%4) for i in range(30)])
penalty=price*2; holding=cost*.25*14/365
budget=float(np.sum(cost*np.maximum(0,2*base_demand-initial))*.72)
capacity=float(np.sum(volume*(initial+np.maximum(0,2*base_demand-initial)))*.72)

def solve(mult,arrival):
    print(f'Solving multiplier={mult}, arrival={arrival+1}',flush=True)
    d=np.maximum(1,np.floor(base_demand*mult+.5)); n=30
    obj=np.r_[cost,holding,holding,penalty,penalty]
    mat=[];low=[];high=[]
    for t in range(2):
        for i in range(n):
            r=np.zeros(150);r[n+t*n+i]=1;r[3*n+t*n+i]=-1
            if t: r[n+i]=-1
            if t==arrival:r[i]=-1
            rhs=(initial[i] if not t else 0)-d[i]
            mat.append(r);low.append(rhs);high.append(rhs)
    r=np.zeros(150);r[:n]=cost;mat.append(r);low.append(-np.inf);high.append(budget)
    for t in range(2):
        r=np.zeros(150)
        if t==arrival:r[:n]=volume
        if t:r[n:2*n]=volume
        mat.append(r);low.append(-np.inf);high.append(capacity-(np.sum(volume*initial) if not t else 0))
    upper=np.r_[np.full(90,np.inf),d,d]
    result=milp(obj,integrality=np.r_[np.ones(n),np.zeros(120)],bounds=Bounds(np.zeros(150),upper),constraints=LinearConstraint(np.array(mat),np.array(low),np.array(high)),options={'time_limit':60,'mip_rel_gap':1e-8})
    assert result.success,result.message
    q=np.rint(result.x[:n]); target=np.maximum(0,2*d+np.floor(f*3+.5)-initial)
    # Uniform-fill baseline, exactly same budget / peak-capacity constraints.
    available=capacity-np.sum(volume*(initial if arrival==0 else np.maximum(0,initial-d)))
    scale=min(1,budget/max(np.sum(cost*target),1),max(0,available)/max(np.sum(volume*target),1e-9))
    qb=np.floor(target*scale)
    def evaluate(qty):
        stock=initial.copy(); inv=[];lost=[];peaks=[]
        for t in range(2):
            if t==arrival:stock=stock+qty
            peaks.append(float(np.dot(volume,stock)))
            lost.append(np.maximum(0,d-stock));stock=np.maximum(0,stock-d);inv.append(stock.copy())
        inv=np.array(inv);lost=np.array(lost)
        purchase=float(cost@qty);hold=float(np.sum(inv*holding));short=float(np.sum(lost*penalty))
        return {'q':qty.tolist(),'ending':inv.tolist(),'lost':lost.tolist(),'purchase':purchase,'holding':hold,'shortage':short,'total':purchase+hold+short,'unmet':float(lost.sum()),'peak':max(peaks)}
    opt=evaluate(q);base=evaluate(qb)
    residual=np.array(mat)@result.x
    assert np.all(residual>=np.array(low)-1e-6) and np.all(residual<=np.array(high)+1e-6)
    assert opt['total']<=base['total']+1e-5
    assert base['purchase']<=budget+1e-6 and base['peak']<=capacity+1e-6
    assert abs(opt['total']-result.fun)<1e-5
    return {'multiplier':mult,'arrival':arrival+1,'demand':d.tolist(),'optimized':opt,'baseline':base,'saving':(base['total']-opt['total'])/base['total'],'status':result.message,'gap':float(result.mip_gap),'constraint_max_error':float(max(np.max(np.maximum(np.array(low)-residual,0)),np.max(np.maximum(residual-np.array(high),0))))}

scenarios=[{'name':name,**solve(m,a)} for name,m,a in [('Normal Demand',1,0),('High Demand',1.35,0),('Supplier Delay',1,1)]]

audit={
 'raw_rows':len(raw),'accepted_rows':len(clean),'exact_duplicates':int(duplicate.sum()),
 'excluded_counts':df.groupby('AuditStatus').size().to_dict(),
 'missing_customer_rows':int(df.MissingCustomer.sum()),'missing_description_rows':int(df.MissingDescription.sum()),
 'accepted_negative_rows':int(clean.Quantity.lt(0).sum()),'accepted_cancellations':int(clean.IsCancellation.sum()),
 'nonstandard_code_rows':int((~df.IsStockItem).sum()),'extreme_quantity_rows':int(df.ExtremeQuantity.sum()),
 'description_conflict_skus':int(clean.groupby('StockCode').Description.nunique().gt(1).sum()),
 'gross_gbp':float(clean.GrossGBP.sum()),'returns_gbp':float(clean.ReturnsGBP.sum()),'net_gbp':float(clean.RevenueGBP.sum()),
 'orders':int(sale.InvoiceNo.nunique()),'products':len(summary),
 'planning_products':int(stats.PlanGrossGBP.gt(0).sum()),'planning_excluded_extreme_rows':int((sale.IsStockItem & sale.ExtremeQuantity & sale.InvoiceDate.ge(start) & sale.InvoiceDate.lt(end)).sum()),
 'duplicate_net_sensitivity_gbp':float(df.loc[duplicate & df.UnitPrice.gt(0),'RevenueGBP'].sum()),
 'source_sha256':hashlib.sha256((DATA/'Online Retail.xlsx').read_bytes()).hexdigest(),
 'reconciliation_error':float(summary.NetGBP.sum()-clean.RevenueGBP.sum()),
 'training_end':'2011-07-17','validation_start':'2011-07-18','validation_end':'2011-09-11','test_start':'2011-09-12','test_end':'2011-12-04',
 'methods_selected':pd.Series([r[2] for r in forecast]).value_counts().to_dict()}

def rows(frame):return json.loads(frame.reset_index().to_json(orient='values'))
bundle={'audit':audit,'months':months,'monthly':rows(monthly),'countries':rows(country),
 'products':[[str(c),summary.loc[c,'Description'],*summary.loc[c,['GrossGBP','ReturnsGBP','NetGBP','StockItem']].tolist(),*by_month.loc[c].tolist()] for c in summary.index],
 'abc':[[str(c),summary.loc[c,'Description'],*stats.loc[c,['PlanGrossGBP','WeeklyMean','WeeklyStd','PlanUnits','PriceGBP','ZeroWeekShare','ABC','XYZ','Class']].tolist()] for c in stats.index],
 'forecast':forecast,'codes':codes,'days':[d.date().isoformat() for d in days],'daily':selected_daily,
 'scenarios':scenarios,'assumptions':{'cost_ratio':.55,'holding_rate':.25,'order_cost':25,'service_z':1.645,'lead_days':7,'lead_std':2,'budget':budget,'capacity':capacity,'initial':initial.tolist(),'volume':volume.tolist(),'penalty':penalty.tolist()},
 'metrics':metric_rows}
(OUT/'analysis.json').write_text(json.dumps(bundle,indent=2,default=lambda x:x.item()),encoding='utf-8')
(OUT/'audit.json').write_text(json.dumps(audit,indent=2),encoding='utf-8')
print(json.dumps({'audit':audit,'scenarios':[{k:s[k] for k in ['name','saving','gap']} for s in scenarios]},indent=2))
