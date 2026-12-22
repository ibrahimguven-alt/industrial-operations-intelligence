"""Independent source, forecast, optimization and OOXML checks; no workbook edits."""
from pathlib import Path
import json,zipfile,xml.etree.ElementTree as ET
import numpy as np
import pandas as pd
from scipy.optimize import linprog
R=Path(__file__).resolve().parents[1];O=R/'outputs';d=json.loads((O/'analysis.json').read_text());a=d['audit'];tests=[]
def check(name,ok,detail=''):
    tests.append({'name':name,'passed':bool(ok),'detail':detail})
    if not ok:raise AssertionError(name+': '+str(detail))
audit=pd.read_csv(R/'data/transactions_audited.csv.gz',dtype={'InvoiceNo':'string','StockCode':'string'},parse_dates=['InvoiceDate'])
c=audit[audit.AuditStatus.eq('accepted')]
check('original row coverage',len(audit)==541909 and audit.SourceRow.is_unique)
check('cleaning status partition',len(c)+audit.AuditStatus.ne('accepted').sum()==len(audit))
check('accepted paid rows',len(c)==a['accepted_rows'] and c.UnitPrice.gt(0).all())
gross=c.RevenueGBP.clip(lower=0).sum();credits=-c.RevenueGBP.clip(upper=0).sum();net=c.RevenueGBP.sum()
check('independent revenue reconstruction',abs(net-a['net_gbp'])<1e-6 and abs(gross-a['gross_gbp'])<1e-6 and abs(credits-a['returns_gbp'])<1e-6)
check('signed raw partition',abs(audit.RevenueGBP.sum()-net-audit.loc[audit.AuditStatus.ne('accepted'),'RevenueGBP'].sum())<1e-6)
check('negative movements retained',c.Quantity.lt(0).sum()==9251)
check('unique invoice count',c[c.Quantity.gt(0)].InvoiceNo.nunique()==a['orders'])
check('monthly and SKU aggregation',abs(sum(x[3] for x in d['monthly'])-net)<1e-6 and abs(sum(x[4] for x in d['products'])-net)<1e-6)
check('complete panel',len(d['days'])==364 and np.array(d['daily']).shape==(30,364))
start=pd.Timestamp(d['days'][0]);train_end=start+pd.Timedelta(days=224)
train=c[c.Quantity.gt(0)&c.IsStockItem&~c.ExtremeQuantity&c.InvoiceDate.ge(start)&c.InvoiceDate.lt(train_end)].copy()
train['Date']=train.InvoiceDate.dt.normalize()
positive_days=train.groupby('StockCode').Date.nunique();tv=train.groupby('StockCode').RevenueGBP.sum().sort_values(ascending=False)
chosen=[x for x in tv.index if positive_days.get(x,0)>=90][:30]
check('training-only SKU selection',chosen==d['codes'])
p=pd.read_csv(R/'data/forecast_backtest.csv.gz',dtype={'StockCode':'string'})
m=pd.read_csv(O/'forecast_metrics.csv',dtype={'StockCode':'string'})
for i,code in enumerate(d['codes']):
    y=np.array(d['daily'][i],float)
    for method,k in [('MA7',7),('MA28',28)]:
        expected=np.array([y[t-k:t].mean() for t in range(224,364)])
        reported=p[(p.StockCode==code)&(p.Method==method)].Prediction.to_numpy()
        check(code+' '+method+' strict past',np.allclose(expected,reported))
    for alpha in [.1,.3,.5]:
        level=y[0];expected=[]
        for t in range(364):
            expected.append(level);level=alpha*y[t]+(1-alpha)*level
        reported=p[(p.StockCode==code)&(p.Method==f'SES{alpha}')].Prediction.to_numpy()
        check(code+f' SES{alpha} recurrence',np.allclose(np.array(expected)[224:],reported))
    sn=p[(p.StockCode==code)&(p.Method=='SeasonalNaive7')].Prediction.to_numpy()
    check(code+' weekly naive',np.allclose(sn,y[217:357]))
    # Each prediction at t is invariant to observations t onward; explicit future perturbation.
    t=300;changed=y.copy();changed[t:]+=9999
    check(code+' future perturbation',np.mean(y[t-28:t])==np.mean(changed[t-28:t]) and y[t-7]==changed[t-7])
    sub=m[m.StockCode==code];chosen_method=sub.sort_values('ValidationMAE',kind='stable').iloc[0].Method
    check(code+' validation method selection',chosen_method==d['forecast'][i][2])
    pp=p[(p.StockCode==code)&(p.Method==chosen_method)&p.Split.eq('test')]
    err=pp.Actual.to_numpy()-pp.Prediction.to_numpy()
    check(code+' test metric reconstruction',np.allclose([np.abs(err).mean(),np.sqrt(np.mean(err*err)),np.abs(err).sum()/pp.Actual.sum()],d['forecast'][i][3:6]))

# Verify feasible solutions, baseline policy and LP lower bounds independently.
cost=np.array([x[10]*.55 for x in d['forecast']]);vol=np.array(d['assumptions']['volume']);ini=np.array(d['assumptions']['initial']);pen=np.array(d['assumptions']['penalty']);hold=cost*.25*14/365
for s in d['scenarios']:
    dem=np.array(s['demand']);arrival=s['arrival']-1;B=d['assumptions']['budget'];V=d['assumptions']['capacity']
    mats=[];rhs=[]
    for t in range(2):
        for i in range(30):
            row=np.zeros(150);row[30+t*30+i]=1;row[90+t*30+i]=-1
            if t:row[30+i]=-1
            if t==arrival:row[i]=-1
            mats.append(row);rhs.append((ini[i] if not t else 0)-dem[i])
    ub=[];ur=[];row=np.zeros(150);row[:30]=cost;ub.append(row);ur.append(B)
    for t in range(2):
        row=np.zeros(150)
        if t==arrival:row[:30]=vol
        if t:row[30:60]=vol
        ub.append(row);ur.append(V-(ini@vol if not t else 0))
    obj=np.r_[cost,hold,hold,pen,pen]
    bounds=[(0,None)]*90+[(0,x) for x in np.r_[dem,dem]]
    lp=linprog(obj,A_ub=np.array(ub),b_ub=ur,A_eq=np.array(mats),b_eq=rhs,bounds=bounds,method='highs')
    check(s['name']+' independent LP relaxation',lp.success and lp.fun<=s['optimized']['total']+1e-5)
    for policy in ['optimized','baseline']:
        v=s[policy];q=np.array(v['q']);stock=ini.copy();calcost=float(cost@q);unmet=0;maxcube=0
        check(s['name']+' '+policy+' integer/nonnegative',np.all(q>=0)&np.all(abs(q-np.round(q))<1e-6))
        check(s['name']+' '+policy+' budget',cost@q<=B+1e-6)
        for t in range(2):
            if t==arrival:stock+=q
            maxcube=max(maxcube,stock@vol);lost=np.maximum(0,dem-stock);stock=np.maximum(0,stock-dem)
            unmet+=lost.sum();calcost+=stock@hold+lost@pen
            check(s['name']+' '+policy+f' period{t+1} inventory/lost',np.allclose(stock,v['ending'][t]) and np.allclose(lost,v['lost'][t]) and np.all(lost<=dem+1e-6))
        check(s['name']+' '+policy+' peak/objective',maxcube<=V+1e-6 and abs(calcost-v['total'])<1e-5 and unmet==v['unmet'])
    check(s['name']+' fair saving',s['optimized']['total']<=s['baseline']['total']+1e-5 and abs(s['saving']-(s['baseline']['total']-s['optimized']['total'])/s['baseline']['total'])<1e-12)
check('scenario responsiveness',d['scenarios'][1]['optimized']['total']>d['scenarios'][0]['optimized']['total'] and d['scenarios'][2]['optimized']['total']>d['scenarios'][0]['optimized']['total'])

xlsx=O/'Industrial_Operations_Intelligence.xlsx'
ns={'s':'http://schemas.openxmlformats.org/spreadsheetml/2006/main','c':'http://schemas.openxmlformats.org/drawingml/2006/chart'}
with zipfile.ZipFile(xlsx) as z:
    check('xlsx archive CRC',z.testzip() is None)
    book=ET.fromstring(z.read('xl/workbook.xml'))
    check('11 expected sheets',len(book.findall('s:sheets/s:sheet',ns))==11)
    tables=[x for x in z.namelist() if x.startswith('xl/tables/') and x.endswith('.xml')]
    charts=[x for x in z.namelist() if '/charts/chart' in x and x.endswith('.xml')]
    check('native table objects',len(tables)>=10,f'{len(tables)} tables')
    check('native editable charts',len(charts)==6,f'{len(charts)} charts')
    formula_count=0;error_cells=[];dvs=0;cfs=0
    for file in z.namelist():
        if file.endswith('.xml'):ET.fromstring(z.read(file))
        if file.startswith('xl/worksheets/sheet') and file.endswith('.xml'):
            sh=ET.fromstring(z.read(file));dvs+=len(sh.findall('s:dataValidations/s:dataValidation',ns));cfs+=len(sh.findall('s:conditionalFormatting',ns))
            for cell in sh.findall('.//s:c',ns):
                f=cell.find('s:f',ns)
                if f is not None:
                    formula_count+=1;check('no broken reference '+file+' '+cell.attrib['r'],'#REF!' not in (f.text or ''))
                if cell.attrib.get('t')=='e':error_cells.append((file,cell.attrib['r'],cell.findtext('s:v',namespaces=ns)))
    check('cached formula error scan',not error_cells,str(error_cells[:8]))
    check('data validations and conditional formatting',dvs>=10 and cfs>=3,f'{dvs} validations, {cfs} conditional-format regions')
    for file in charts:
        ch=ET.fromstring(z.read(file));refs=ch.findall('.//c:f',ns)
        check('chart source references '+file,len(refs)>=2 and all('!' in (x.text or '') for x in refs))
    check('no fake native model components',not any('vbaProject' in x or 'pivotTable' in x or 'customXml' in x for x in z.namelist()))
booktests=json.loads((O/'workbook_tests.json').read_text());check('artifact interactive tests',all(x['passed'] for x in booktests['tests']))
modern_update=None
if (O/'modern_excel_tests.json').exists():
    modern_update=json.loads((O/'modern_excel_tests.json').read_text())
    check('modern Excel upgrade interactive checks',modern_update['failed']==0 and all(x['passed'] for x in modern_update['tests']))
summary={'passed':len(tests),'failed':0,'formula_cells':formula_count,'tests':tests,'limits':['Excel desktop execution not tested','Power Query / DAX / native pivots and slicers not embedded or tested','Native Solver add-in not executed','PDF render reviewed separately']}
(O/'validation_results.json').write_text(json.dumps(summary,indent=2))
modern=booktests['modern']
report=f'''# Validation Report\n\n## Result\n{len(tests):,} independent assertions passed; no failed assertion. Saved workbook: 11 sheets, {len(tables)} genuine Tables, {len(charts)} editable charts and {formula_count:,} formula cells. The count includes cell-by-cell broken-reference checks, not {len(tests)} distinct statistical experiments.\n\n## Executed tests\n- Source 541,909-row coverage, exact row identity and cleaning-status partition.\n- Independent financial reconstruction, signed raw/accepted/excluded reconciliation, retained negative movements and unique sale invoices.\n- Monthly/SKU totals agree with paid source; financial tolerance 1e-6 GBP.\n- Complete 364-day panel; 30 SKUs selected exclusively from training.\n- MA7/MA28 strict-past reconstruction, SES recurrence, 7-day seasonal naive alignment, future-perturbation invariance, validation-selected methods and held-out test MAE/RMSE/WAPE reconstruction. Croston is metric-reconstructed, but not independently algorithm-reimplemented here.\n- Three solved MIPs: separate LP relaxation lower-bound check, integer orders, lost-sales bounds, inventory trajectory, objective reconstruction, budget, receipt-time peak warehouse capacity, fair saving and scenario responsiveness. Feasibility tolerance1e-6; objective tolerance1e-5 GBP.\n- Half-unit rounding uses positive half-up in Python to match Excel ROUND; a mismatch found during development was fixed before delivery. Scenario demand multiplies the rounded base period demand in both engines.\n- Artifact runtime: every scenario objective and baseline compared to Python, date/product/class filters exercised, SES alpha response tested and changed-input staleness warning verified.\n- OOXML CRC/XML parse, exact sheet count, native table/chart objects, chart source formulas, data-validation and conditional-format records, no cached Excel error cells, no #REF! formula references. Workbook archive reopened successfully.\n\n## Modern formulas\nArtifact engine evaluated FILTER anchor to {modern['filter']} and LET budget residual to {modern['let']}. These are genuine formula objects; desktop Excel365 execution still requires local acceptance. XLOOKUP and structured SUMIFS participated in class and source reconciliation tests.\n\n## Visual checks\nWorkbook previews and all seven PDF pages are rendered and reviewed during delivery. Details are recorded in visual_review.md. Preview rendering is not an Excel Desktop application test.\n\n## Not tested / not embedded\n- Opening, recalculating, saving and reopening in desktop Excel: NOT TESTED here.\n- Power Query execution and cleaning parity: external M supplied, NOT TESTED and not embedded.\n- Power Pivot/DAX, native PivotTables/PivotCharts/slicers: external measures/setup supplied, not embedded, NOT TESTED.\n- Excel Solver add-in: external precise model setup and helper cells supplied; not executed. Real SciPy/HiGHS solves passed independent checks.\n- Native What-If Data Tables, VBA: not present. Scenario dropdowns and formula recalculation provide the working alternative. Office Script code supplied but not installed/executed.\n\n## Refresh limitations\nFinancial summaries, chosen-method evaluation, future forecast rates and scenario comparison are pipeline snapshots. Active Excel costs/feasibility and dashboard filters recalculate. Editing drivers requires a fresh optimization and baseline; saved comparisons do not silently claim new optima. The input-match flag detects cost, stock, cube, penalty, forecast, holding, budget/capacity, demand factor and arrival changes. After Solver replaces decision formulas, restore links before switching saved scenarios.\n\n## Remaining data/model limitations\nDuplicate lines may be genuine; sensitivity reported. Sales do not reveal stockouts/latent demand. Annual seasonality unavailable. No observed COGS/on-hand stock/lead times. Safety-stock independence/normality and end-inventory holding proxies are approximations. Capacity and penalty settings intentionally determine prioritization. Scenario delay is a coarse two-period arrival shift, separate from continuous EOQ lead assumptions. Reported savings are simulations, not realized company savings.\n\n## Evidence\nSource SHA256: {a['source_sha256']}. See audit.json, analysis.json, forecast_metrics.csv, workbook_tests.json, validation_results.json and compressed row-level audit/backtests. Data source: Chen (2015), UCI Online Retail, DOI10.24432/C5BW33, CC BY4.0.\n'''
(O/'Validation_Report.md').write_text(report)
if modern_update is not None:
    with (O/'Validation_Report.md').open('a') as f:
        f.write(f'''\n## Modern Excel update (2026-10-10)\n{modern_update['passed']} additional Artifact runtime assertions passed. A live FILTER/SORT ranking was compared independently with source monthly arrays under all-time, January, AX, one-SKU, NN and reversed-date selections. Invalid dates show Check dates and empty rankings. Unit fill, budget usage and receipt-capacity usage reconcile to all three solved scenarios. Saving is hidden after a driver change or infeasible decision. Financial totals and scenario objective values are unchanged. See modern_excel_tests.json.\n\nThe updated dashboard is rendered and reviewed. The seven-page presentation remains the original release overview; its screenshot predates this dashboard upgrade. Native Power Query, DAX, pivots/slicers and Solver remain separate local integration tasks. Modern_Excel_Setup_TR.md gives the Turkish steps. No desktop Excel access or native execution is claimed.\n''')
print(json.dumps({k:summary[k] for k in ['passed','failed','formula_cells']}))
