import fs from 'node:fs/promises';
import path from 'node:path';
import {fileURLToPath} from 'node:url';
import {Workbook,SpreadsheetFile,FileBlob} from '@oai/artifact-tool';
process.on('uncaughtException',e=>{console.error('BUILD ERROR',e.message);console.error(e.stack?.split('\n').filter(x=>x.length<500).slice(-7).join('\n'));process.exit(1);});
const root=process.env.IOI_PROJECT_ROOT || path.resolve(path.dirname(fileURLToPath(import.meta.url)),'..');
const out=path.join(root,'outputs');
const d=JSON.parse(await fs.readFile(path.join(out,'analysis.json'),'utf8'));
if(process.argv.includes('--repair')){
 const rw=await SpreadsheetFile.importXlsx(await FileBlob.load(path.join(out,'Industrial_Operations_Intelligence.xlsx')));
 const ab=rw.worksheets.getItem('04_ABC_XYZ');const last=8+d.abc.length;
 ab.getRange('R9:R19').formulas=Array.from({length:11},(_,i)=>[`=INDEX(J9:J${last},Q${i+9},1)+INDEX(I9:I${last},Q${i+9},1)`]);
 ab.charts.deleteAll();const pc=ab.charts.add('line',ab.getRange('Q8:R19'));pc.title='Revenue concentration at selected ranks';pc.setPosition('Q22','AC39');pc.hasLegend=false;pc.titleTextStyle.typeface='Arial';pc.titleTextStyle.fontSize=14;pc.xAxis={axisType:'textAxis',textStyle:{typeface:'Arial',fontSize:10}};pc.yAxis={numberFormatCode:'0%',numberFormatSourceLinked:false,textStyle:{typeface:'Arial',fontSize:10}};pc.series.items[0].line={fill:'#12B8B0',style:'solid',width:2};
 const ds=rw.worksheets.getItem('09_EXECUTIVE_DASHBOARD');ds.charts.deleteAll();
 for(const [ty,ra,ti,from,to,num] of [['line','A67:B80','Net revenue by month (GBP)','A18','I31','"£"0.0,,"m"'],['bar','D67:E76','ABC-XYZ product counts (52-week scope)','J18','P31','#,##0'],['line','G67:I79','Selected SKU actual vs MA7 (units/week)','A34','I47','#,##0'],['bar','K67:M70','Saved scenario costs (GBP)','J34','P47','"£"0,"k"']]){
  const ch=ds.charts.add(ty,ds.getRange(ra));ch.title=ti;ch.setPosition(from,to);ch.titleTextStyle.typeface='Arial';ch.titleTextStyle.fontSize=14;ch.legend={position:'bottom',textStyle:{typeface:'Arial',fontSize:11}};ch.xAxis={axisType:'textAxis',textStyle:{typeface:'Arial',fontSize:10}};ch.yAxis={numberFormatCode:num,numberFormatSourceLinked:false,textStyle:{typeface:'Arial',fontSize:10}};ch.series.items.forEach((v,i)=>{v.fill=['#12B8B0','#2879D0'][i%2];if(ty==='line')v.line={fill:['#12B8B0','#2879D0'][i%2],style:'solid',width:2};});
 }
 ds.getRange('I49').values=[['TOP 5 ALL-TIME NET PRODUCTS']];
 const tp=d.products.filter(x=>x[5]===1).sort((a,b)=>b[4]-a[4]).slice(0,5);for(let i=0;i<5;i++){let r=d.products.findIndex(x=>x[0]===tp[i][0])+9;ds.getRange(`I${51+i}:J${51+i}`).formulas=[[`='01_DATA'!A${r}`,`='01_DATA'!T${r}`]];}
 rw.recalculate();const err=await rw.inspect({kind:'match',searchTerm:'#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A|#NUM!|#NULL!|#SPILL!|#CALC!',options:{useRegex:true,maxResults:50},maxChars:4000});console.log('FINAL SCAN',err.ndjson);await fs.writeFile(path.join(out,'formula_scan.ndjson'),err.ndjson);
 if(ab.getRange('R19').values[0][0]<.999999)throw Error('Pareto total failed');
 for(const [n,r] of [['00_README','A1:N22'],['01_DATA','A1:U16'],['02_DATA_MODEL','A1:AE16'],['03_SALES_ANALYSIS','A1:Q25'],['04_ABC_XYZ','A1:P16'],['05_DEMAND_FORECAST','A1:Q16'],['06_INVENTORY','A1:T16'],['07_OPTIMIZATION','A1:AD17'],['08_SCENARIOS','A1:P16'],['10_VALIDATION','A1:L16'],['04_ABC_XYZ','Q8:AC40'],['09_EXECUTIVE_DASHBOARD','A1:P64']]){
  const png=await rw.render({sheetName:n,range:r,scale:n==='09_EXECUTIVE_DASHBOARD'?1.5:1,format:'png'});await fs.writeFile(path.join(out,n+(r==='Q8:AC40'?'_pareto':'')+'.png'),new Uint8Array(await png.arrayBuffer()));
 }
 await (await SpreadsheetFile.exportXlsx(rw)).save(path.join(out,'Industrial_Operations_Intelligence.xlsx'));console.log('REOPENED, REPAIRED AND EXPORTED');process.exit(0);
}
const wb=Workbook.create();
const names=['00_README','01_DATA','02_DATA_MODEL','03_SALES_ANALYSIS','04_ABC_XYZ','05_DEMAND_FORECAST','06_INVENTORY','07_OPTIMIZATION','08_SCENARIOS','09_EXECUTIVE_DASHBOARD','10_VALIDATION'];
const s={};for(const n of names)s[n]=wb.worksheets.add(n);
const navy='#12243B',teal='#12B8B0',blue='#2879D0',ink='#25364A',muted='#697A8C',amber='#FFF1CC';
const money='"£"#,##0.00;[Red]("£"#,##0.00)';
function col(i){let t='';while(i){i--;t=String.fromCharCode(65+i%26)+t;i=Math.floor(i/26);}return t;}
function val(sh,a,v){sh.getRange(a).values=[[v]];}
function fx(sh,a,v){sh.getRange(a).formulas=[[v]];}
function block(sh,a,rows){sh.getRange(a).write(rows);}
function title(sh,text,sub,last='N'){
 sh.showGridLines=false;sh.tabColor=navy;sh.getRange(`A1:${last}45`).format.font={name:'Arial',size:10,color:ink};
 sh.getRange(`A1:${last}45`).format.columnWidth=15;sh.getRange(`A1:${last}45`).format.rowHeight=22;
 sh.getRange(`A2:${last}2`).merge();val(sh,'A2',text);sh.getRange('A2').format.font={name:'Arial',size:16,bold:true,color:navy};
 sh.getRange(`A3:${last}3`).merge();val(sh,'A3',sub);sh.getRange('A3').format.font={name:'Arial',size:10,color:muted};sh.getRange('A3').format.rowHeight=28;
}
function table(sh,start,headers,rows,name){
 const r=start;block(sh,`A${r}`,[headers,...rows]);const end=r+rows.length;
 const range=`A${r}:${col(headers.length)}${end}`;
 sh.getRange(range).format.font={name:'Arial',size:10,color:ink};sh.getRange(range).format.rowHeight=21;
 const t=sh.tables.add(range,true,name);t.style='TableStyleMedium2';
 sh.getRange(`A${r}:${col(headers.length)}${r}`).format={fill:navy,font:{name:'Arial',bold:true,color:'#FFFFFF',size:10},rowHeight:40,wrapText:true,verticalAlignment:'center',horizontalAlignment:'center'};
 sh.freezePanes.freezeRows(r);sh.freezePanes.freezeColumns(1);return end;
}
function chart(sh,type,ranges,titleText,from,to,currency=false){
 const c=sh.charts.add(type,Array.isArray(ranges)?ranges.map(r=>sh.getRange(r)):sh.getRange(ranges));
 c.title=titleText;c.titleTextStyle.fontSize=14;c.titleTextStyle.typeface='Arial';
 c.legend={position:'bottom',textStyle:{typeface:'Arial',fontSize:11}};
 c.xAxis={axisType:'textAxis',textStyle:{typeface:'Arial',fontSize:10}};
 c.yAxis={numberFormatCode:currency?'"£"0.0,,"m"':'#,##0',numberFormatSourceLinked:false,textStyle:{typeface:'Arial',fontSize:10}};
 c.setPosition(from,to);c.series.items.forEach((v,i)=>{v.fill=[teal,blue,'#7F8FA6'][i%3];if(type==='line')v.line={fill:[teal,blue,'#7F8FA6'][i%3],style:'solid',width:2};});
 return c;
}
const read=s['00_README'];title(read,'INDUSTRIAL OPERATIONS INTELLIGENCE','Data-Driven Supply Chain, Inventory & Operations Optimization');
const notes=[
 ['Purpose','Excel decision support system using UCI Online Retail transactions.'],
 ['Real data','2010-12-01 to 2011-12-09. Historical sales in GBP, not current trading data.'],
 ['Primary view','09_EXECUTIVE_DASHBOARD: edit month indices, class and product selectors.'],
 ['Color legend','Amber = editable simulation input. Blue = source evidence. Formula cells = calculations.'],
 ['Data storage','Full source and audited row-level data are in data/. Excel stores compact SKU/month summaries.'],
 ['Forecast split','224 training days, 56 validation days, 84 test days. Complete weeks only.'],
 ['Inventory assumptions','Cost ratio, service level, lead time, initial stock, cube and penalty are SIMULATED.'],
 ['Scenario workflow','Select 1-3 on 08_SCENARIOS. Saved SciPy decisions load into the active Excel model.'],
 ['After input changes','Excel recalculates costs and constraints. Re-run Solver/Python for a new optimum.'],
 ['Comparison scope','Scenario comparison is a labelled saved solve, not a live optimizer.'],
 ['Native Excel limits','Power Query, Power Pivot/DAX, PivotTables, slicers and Solver add-in are NOT embedded.'],
 ['Integration files','PowerQuery_Clean.m, Measures.dax, Solver_Integration.md and Load_Solution.ts.'],
 ['Real Excel features','Tables, structured formulas, validation, conditional formatting and editable charts.'],
 ['Verification scope','Artifact calculation, OOXML and Python tests performed. Desktop Excel not available.'],
 ['Reproduction','Run src/analyze.py, then src/build_workbook.mjs. See Technical_Documentation.md.'],
 ['Portfolio disclosure','Describe this as AI-assisted work. Explain the assumptions and model before claiming proficiency.']
];block(read,'A6',notes);read.getRange('A6:A21').format.font.bold=true;read.getRange('A6:A21').format.columnWidth=25;read.getRange('B6:B21').format.columnWidth=110;
const data=s['01_DATA'];title(data,'Sales source summaries','Source: Chen (2015), UCI Online Retail, DOI 10.24432/C5BW33. CC BY 4.0. GBP.', 'U');
val(data,'A5','Source URL');val(data,'B5','https://archive.ics.uci.edu/dataset/352/online+retail');
val(data,'A6','Selected net revenue = sum of month columns selected on the dashboard. Returns are retained.');
const pn=d.products.length,pe=8+pn;
table(data,8,['StockCode','Description','GrossGBP','ReturnsGBP','NetGBP','StockItem',...d.months,'SelectedNetGBP','Class'],d.products.map(x=>[...x,null,null]),'SalesSource');
data.getRange('B1:B45').format.columnWidth=42;data.getRange(`C9:E${pe}`).setNumberFormat(money);data.getRange(`G9:T${pe}`).setNumberFormat(money);console.log('DATA written');
const abc=s['04_ABC_XYZ'];title(abc,'ABC-XYZ portfolio analysis','Planning scope: complete 52 weeks; gross product sales; service codes and extreme quantities excluded.','P');
block(abc,'A5',[['A threshold',.8,'B threshold',.95,'X CV threshold',.5,'Y CV threshold',1]]);
for(const a of ['B5','D5','F5','H5']){abc.getRange(a).format.fill=amber;abc.getRange(a).dataValidation={rule:{type:'decimal',operator:'between',formula1:0,formula2:a==='B5'||a==='D5'?1:10}};}
abc.getRange('B5').setNumberFormat('0.0%');abc.getRange('D5').setNumberFormat('0.0%');
const ae=8+d.abc.length;
val(abc,'P5','Planning gross total');fx(abc,'Q5',`=SUM(C9:C${ae})`);
table(abc,8,['StockCode','Description','PlanGrossGBP','WeeklyMean','WeeklyStd','PlanUnits','PriceGBP','ZeroWeekShare','RevenueShare','PriorCumulative','CV','ABC','XYZ','Class','Policy'],d.abc.map(x=>[...x.slice(0,8),null,null,null,null,null,null,null]),'ABCXYZ');
const af=[];for(let r=9;r<=ae;r++)af.push([
 `=C${r}/$Q$5`,r===9?'=0':`=J${r-1}+I${r-1}`,
 `=IF(D${r}=0,0,E${r}/D${r})`,`=IF(C${r}=0,"N",IF(J${r}<$B$5,"A",IF(J${r}<$D$5,"B","C")))`,
 `=IF(D${r}=0,"N",IF(K${r}<=$F$5,"X",IF(K${r}<=$H$5,"Y","Z")))`,`=L${r}&M${r}`,
 `=IF(L${r}="N","Outside planning scope",IF(L${r}="A",IF(M${r}="X","Continuous review","Frequent review; buffer risk"),IF(M${r}="Z","Small lots; intermittent review","Periodic review")))`
]);abc.getRange(`I9:O${ae}`).formulas=af;
abc.getRange('B1:B45').format.columnWidth=42;abc.getRange('O1:O45').format.columnWidth=37;
abc.getRange(`C9:C${ae}`).setNumberFormat(money);abc.getRange(`G9:G${ae}`).setNumberFormat(money);abc.getRange(`H9:J${ae}`).setNumberFormat('0.0%');abc.getRange(`D9:E${ae}`).setNumberFormat('#,##0.0');
abc.getRange(`K9:K${ae}`).conditionalFormats.add('colorScale',{colors:['#DEF4F0','#FFF1CC','#F5B9B9'],thresholds:['min','50%','max']});
// Fixed source-rank tables: keyed mapping resolves row links once, avoiding millions of lookup dependencies.
const abcRow=new Map(d.abc.map((x,i)=>[x[0],i+9]));
const df=[];for(let r=9;r<=pe;r++)df.push([`=SUM(INDEX(G${r}:S${r},1,'09_EXECUTIVE_DASHBOARD'!$B$5):INDEX(G${r}:S${r},1,'09_EXECUTIVE_DASHBOARD'!$E$5))`,`='04_ABC_XYZ'!N${abcRow.get(d.products[r-9][0])}`]);data.getRange(`T9:U${pe}`).formulas=df;
console.log('ABC and linked data written');
const model=s['02_DATA_MODEL'];title(model,'Model architecture and demand source','Physical worksheet tables. Native Power Pivot model is supplied as an integration recipe, not embedded.','AE');
val(model,'A5','FactTransactions -> DimProduct (StockCode), DimDate (Date), DimCustomer (CustomerID).');
val(model,'A6','Below: complete daily quantity panel for 30 SKUs chosen using training data only. Zero = no recorded sale.');
table(model,8,['Date',...d.codes],d.days.map((day,i)=>[new Date(day+'T00:00:00Z'),...d.daily.map(x=>x[i])]),'DailyDemand');model.getRange('A9:A372').setNumberFormat('yyyy-mm-dd');model.getRange('B9:AE372').setNumberFormat('#,##0');
const sales=s['03_SALES_ANALYSIS'];title(sales,'Sales and return performance','Financial reporting includes all accepted paid lines, including postage and valid credits.','N');
block(sales,'A5',[['Start month',null,'End month',null],['Scope','Order count and AOV use all products in the selected date interval.']]);fx(sales,'B5',"='09_EXECUTIVE_DASHBOARD'!B5");fx(sales,'D5',"='09_EXECUTIVE_DASHBOARD'!E5");
table(sales,9,['Month','GrossGBP','ReturnsGBP','NetGBP','Orders','AOV_GBP','InDateRange'],d.monthly.map(x=>[...x,null,null]),'MonthlySales');
sales.getRange('F10:G22').formulas=d.monthly.map((x,i)=>[`=D${10+i}/E${10+i}`,`=IF(AND(${i+1}>=$B$5,${i+1}<=$D$5),1,0)`]);sales.getRange('B10:D22').setNumberFormat(money);sales.getRange('F10:F22').setNumberFormat(money);
table(sales,27,['Country','GrossGBP','ReturnsGBP','NetGBP'],d.countries,'CountrySales');sales.getRange(`B28:D${27+d.countries.length}`).setNumberFormat(money);sales.getRange('A1:A45').format.columnWidth=25;
chart(sales,'line',['A9:A22','B9:B22','C9:C22','D9:D22'],'Monthly gross, returns and net (GBP)','I8','Q25',true);
const fore=s['05_DEMAND_FORECAST'];title(fore,'Demand forecast and backtest','Methods chosen on validation MAE. Test metrics are frozen pipeline results; the selected-SKU demonstration is live.','Q');
block(fore,'A5',[['Selected SKU',null,'Demonstration alpha',.3],['Live grid','MA7, MA28, SES and 7-day seasonal naive. First 224 days train; next 56 validation; final 84 test.']]);
fx(fore,'B5',`=IF('09_EXECUTIVE_DASHBOARD'!K5="All","${d.codes[0]}",'09_EXECUTIVE_DASHBOARD'!K5)`);fore.getRange('D5').format.fill=amber;fore.getRange('D5').dataValidation={rule:{type:'decimal',operator:'between',formula1:0.01,formula2:.99}};
table(fore,10,['StockCode','Description','ChosenMethod','TestMAE','TestRMSE','TestWAPE','DailyForecast','DailyStd','DailyMean','YearUnits','MeanPriceGBP'],d.forecast,'ForecastSummary');
fore.getRange('B1:B45').format.columnWidth=42;fore.getRange('C1:C45').format.columnWidth=22;fore.getRange('D11:E40').setNumberFormat('#,##0.00');fore.getRange('F11:F40').setNumberFormat('0.0%');fore.getRange('G11:I40').setNumberFormat('#,##0.00');fore.getRange('K11:K40').setNumberFormat(money);
val(fore,'A43','Live selected-product demonstration. Changing alpha affects this grid, not saved method selection or scenario solves.');
const live=d.days.map((day,i)=>[new Date(day+'T00:00:00Z'),null,null,null,null,null,i<224?'train':i<280?'validation':'test',null,null,null,null]);
table(fore,46,['Date','Actual','MA7','MA28','SES','SeasonalNaive7','Split','SES_AbsError','SES_SqError','MA7_AbsError','SNaive7_AbsError'],live,'LiveBacktest');
const lf=[];for(let r=47;r<=410;r++)lf.push([
 `=INDEX('02_DATA_MODEL'!$B$9:$AE$372,${r-46},MATCH($B$5,'02_DATA_MODEL'!$B$8:$AE$8,0))`,
 r===47?'=B47':`=AVERAGE(B${Math.max(47,r-7)}:B${r-1})`,r===47?'=B47':`=AVERAGE(B${Math.max(47,r-28)}:B${r-1})`,
 r===47?'=B47':`=$D$5*B${r-1}+(1-$D$5)*E${r-1}`,
 r>=54?`=B${r-7}`:r===47?'=B47':`=AVERAGE(B47:B${r-1})`
]);fore.getRange('B47:F410').formulas=lf;fore.getRange('H47:K410').formulas=Array.from({length:364},(_,i)=>{let r=i+47;return [`=ABS(B${r}-E${r})`,`=(B${r}-E${r})^2`,`=ABS(B${r}-C${r})`,`=ABS(B${r}-F${r})`];});fore.getRange('A47:A410').setNumberFormat('yyyy-mm-dd');fore.getRange('B47:K410').setNumberFormat('#,##0.00');
block(fore,'M46',[['Live test metric','SES','MA7','SeasonalNaive7'],['MAE',null,null,null],['RMSE',null,null,null],['WAPE',null,null,null]]);
fx(fore,'N47','=AVERAGE(H327:H410)');fx(fore,'O47','=AVERAGE(J327:J410)');fx(fore,'P47','=AVERAGE(K327:K410)');fx(fore,'N48','=SQRT(AVERAGE(I327:I410))');
fx(fore,'N49','=IF(SUM(B327:B410)=0,"n.a.",SUM(H327:H410)/SUM(B327:B410))');fx(fore,'O49','=IF(SUM(B327:B410)=0,"n.a.",SUM(J327:J410)/SUM(B327:B410))');fx(fore,'P49','=IF(SUM(B327:B410)=0,"n.a.",SUM(K327:K410)/SUM(B327:B410))');
const inv=s['06_INVENTORY'];title(inv,'Inventory policy laboratory','SIMULATED costs, lead times, cube and initial stock. Demand and sales prices are historical evidence.','T');
block(inv,'A5',[['Cost ratio',.55,'Holding/year',.25,'Order cost GBP',25,'Service z',1.645],['Lead mean days',7,'Lead std days',2,'Penalty/price',2]]);
for(const a of ['B5','D5','F5','H5','B6','D6','F6']){inv.getRange(a).format.fill=amber;inv.getRange(a).dataValidation={rule:{type:'decimal',operator:'greaterThan',formula1:0}};}
inv.getRange('B5').setNumberFormat('0.0%');inv.getRange('D5').setNumberFormat('0.0%');inv.getRange('F5').setNumberFormat(money);
table(inv,10,['StockCode','Description','DailyForecast','DailyStd','DailyMean','SalePriceGBP','CostGBP','AnnualDemand','EOQ','SafetyStock','ROP','InitialStock','Cube_m3','ShortageCostGBP','Turnover_Model','AnnualCarryGBP','Health','MarginProxy'],d.forecast.map((x,i)=>[x[0],x[1],null,null,null,null,null,null,null,null,null,d.assumptions.initial[i],d.assumptions.volume[i],null,null,null,null,null]),'InventoryPolicy');
const inf=[];for(let r=11;r<=40;r++)inf.push([
 `=_xlfn.XLOOKUP(A${r},ForecastSummary[StockCode],ForecastSummary[DailyForecast],"Missing SKU",0)`,`='05_DEMAND_FORECAST'!H${r}`,`='05_DEMAND_FORECAST'!I${r}`,`='05_DEMAND_FORECAST'!K${r}`,`=F${r}*$B$5`,`=C${r}*365`,
 `=SQRT(2*H${r}*$F$5/(G${r}*$D$5))`,`=$H$5*SQRT($B$6*D${r}^2+E${r}^2*$D$6^2)`,`=C${r}*$B$6+J${r}`
]);inv.getRange('C11:K40').formulas=inf;
inv.getRange('N11:R40').formulas=Array.from({length:30},(_,i)=>{let r=i+11;return [`=F${r}*$F$6`,`=H${r}/(I${r}/2+J${r})`,`=(I${r}/2+J${r})*G${r}*$D$5`,`=IF(L${r}<K${r},"Below ROP","Above ROP")`,`=1-G${r}/F${r}`];});
inv.getRange('B1:B45').format.columnWidth=42;inv.getRange('L11:M40').format.fill=amber;inv.getRange('L11:M40').dataValidation={rule:{type:'decimal',operator:'greaterThanOrEqual',formula1:0}};inv.getRange('G11:G40').setNumberFormat(money);inv.getRange('F11:F40').setNumberFormat(money);inv.getRange('N11:N40').setNumberFormat(money);inv.getRange('P11:P40').setNumberFormat(money);inv.getRange('M11:M40').setNumberFormat('0.000');inv.getRange('R11:R40').setNumberFormat('0.0%');inv.getRange('C11:K40').setNumberFormat('#,##0.00');inv.getRange('F11:G40').setNumberFormat(money);
inv.getRange('Q11:Q40').conditionalFormats.add('containsText',{text:'Below',format:{fill:'#FCE4E4',font:{color:'#AF3030'}}});
val(inv,'A44','Turnover is modeled demand / modeled average stock; observed stock turnover is unavailable.');
val(inv,'A45','MarginProxy is simulated sales margin, not observed profitability. EOQ annualizes a 28-day planning forecast.');
const scenario=s['08_SCENARIOS'];title(scenario,'Scenario controls and saved solve comparison','Outputs below are saved SciPy/HiGHS solutions. Re-run optimization after changing any input.','P');
val(scenario,'A4','Active scenario ID');val(scenario,'B4',1);scenario.getRange('B4').format.fill=amber;scenario.getRange('B4').dataValidation={rule:{type:'whole',operator:'between',formula1:1,formula2:3}};
block(scenario,'A6',[['Active drivers',null,null,null,null,null],['Driver labels','Scenario','Demand factor','Arrival period','Budget GBP','Capacity m3']]);
scenario.getRange('B6:F6').formulas=[['=INDEX(B11:B13,$B$4)','=INDEX(C11:C13,$B$4)','=INDEX(D11:D13,$B$4)','=INDEX(E11:E13,$B$4)','=INDEX(F11:F13,$B$4)']];
table(scenario,10,['ID','Scenario','DemandFactor','ArrivalPeriod','BudgetGBP','Capacity_m3','BaselineCostGBP','OptimizedCostGBP','Saving','BaselineUnmet','OptimizedUnmet','PurchaseGBP','HoldingGBP','ShortageGBP','Peak_m3'],d.scenarios.map((x,i)=>[i+1,x.name,x.multiplier,x.arrival,d.assumptions.budget,d.assumptions.capacity,x.baseline.total,x.optimized.total,x.saving,x.baseline.unmet,x.optimized.unmet,x.optimized.purchase,x.optimized.holding,x.optimized.shortage,x.optimized.peak]),'ScenarioSnapshots');
scenario.getRange('C11:F13').format.fill=amber;scenario.getRange('C11:C13').dataValidation={rule:{type:'decimal',operator:'greaterThan',formula1:0}};scenario.getRange('D11:D13').dataValidation={rule:{type:'whole',operator:'between',formula1:1,formula2:2}};scenario.getRange('E11:F13').dataValidation={rule:{type:'decimal',operator:'greaterThan',formula1:0}};scenario.getRange('B1:B45').format.columnWidth=28;scenario.getRange('G11:H13').setNumberFormat(money);scenario.getRange('E11:E13').setNumberFormat(money);scenario.getRange('L11:N13').setNumberFormat(money);scenario.getRange('I11:I13').setNumberFormat('0.0%');scenario.getRange('F11:F13').setNumberFormat('0.000');scenario.getRange('O11:O13').setNumberFormat('0.000');
val(scenario,'A16','Snapshot decision table below is the source for the active model. Solver can replace the linked decision cells.');
table(scenario,19,['ScenarioID','StockCode','Order','End1','End2','Lost1','Lost2','BaselineOrder','CostGBP','InitialStock','Cube','Penalty','DailyForecast','DailyStd','DailyMean','Holding14GBP'],d.scenarios.flatMap((x,t)=>d.codes.map((c,i)=>[t+1,c,x.optimized.q[i],x.optimized.ending[0][i],x.optimized.ending[1][i],x.optimized.lost[0][i],x.optimized.lost[1][i],x.baseline.q[i],d.forecast[i][10]*.55,d.assumptions.initial[i],d.assumptions.volume[i],d.assumptions.penalty[i],d.forecast[i][6],d.forecast[i][7],d.forecast[i][8],d.forecast[i][10]*.55*.25*14/365])),'DecisionSnapshots');
const opt=s['07_OPTIMIZATION'];title(opt,'30-SKU constrained replenishment model','Two 14-day periods, lost sales, one order per SKU. Decision cells I:M. Minimize total modeled cost.','AD');
block(opt,'A5',[['Budget GBP',null,'Capacity m3',null,'Demand factor',null,'Arrival period',null],['Total cost GBP',null,'Baseline GBP',null,'Saving',null,'Constraint state',null],['Input status',null]]);
opt.getRange('B5').formulas=[["='08_SCENARIOS'!E6"]];fx(opt,'D5',"='08_SCENARIOS'!F6");fx(opt,'F5',"='08_SCENARIOS'!C6");fx(opt,'H5',"='08_SCENARIOS'!D6");
table(opt,10,['StockCode','CostGBP','Cube_m3','Demand1','Demand2','InitialStock','Hold14GBP','PenaltyGBP','Order_q','End1','End2','Lost1','Lost2','PurchaseGBP','HoldingGBP','ShortageGBP','TotalGBP','Balance1','Balance2','Peak1_m3','Peak2_m3','Baseline_q','BaseEnd1','BaseEnd2','BaseLost1','BaseLost2','BaseCostGBP','BasePeak1','BasePeak2','BasePurchaseGBP'],d.codes.map(c=>[c,...Array(29).fill(null)]),'Optimization');
const of=[];for(let i=0;i<30;i++){let r=i+11;of.push([
 `='06_INVENTORY'!G${r}`,`='06_INVENTORY'!M${r}`,`=MAX(1,ROUND(MAX(1,ROUND('06_INVENTORY'!C${r}*14,0))*$F$5,0))`,`=D${r}`,`='06_INVENTORY'!L${r}`,`=B${r}*'06_INVENTORY'!$D$5*14/365`,`='06_INVENTORY'!N${r}`,
 ...['C','D','E','F','G'].map(c=>`=INDEX('08_SCENARIOS'!$${c}$20:$${c}$109,('08_SCENARIOS'!$B$4-1)*30+${i+1})`),
 `=B${r}*I${r}`,`=G${r}*(J${r}+K${r})`,`=H${r}*(L${r}+M${r})`,`=SUM(N${r}:P${r})`,
 `=J${r}-F${r}-IF($H$5=1,I${r},0)-L${r}+D${r}`,`=K${r}-J${r}-IF($H$5=2,I${r},0)-M${r}+E${r}`,
 `=C${r}*(F${r}+IF($H$5=1,I${r},0))`,`=C${r}*(J${r}+IF($H$5=2,I${r},0))`,
 `=INDEX('08_SCENARIOS'!$H$20:$H$109,('08_SCENARIOS'!$B$4-1)*30+${i+1})`,
 `=MAX(0,F${r}+IF($H$5=1,V${r},0)-D${r})`,`=MAX(0,W${r}+IF($H$5=2,V${r},0)-E${r})`,
 `=MAX(0,D${r}-F${r}-IF($H$5=1,V${r},0))`,`=MAX(0,E${r}-W${r}-IF($H$5=2,V${r},0))`,
 `=B${r}*V${r}+G${r}*(W${r}+X${r})+H${r}*(Y${r}+Z${r})`,`=C${r}*(F${r}+IF($H$5=1,V${r},0))`,`=C${r}*(W${r}+IF($H$5=2,V${r},0))`,`=B${r}*V${r}`
]);}opt.getRange('B11:AD40').formulas=of;
fx(opt,'B6','=SUM(Q11:Q40)');fx(opt,'D6','=SUM(AA11:AA40)');fx(opt,'F6','=(D6-B6)/D6');
block(opt,'AE10',[['OrderIntError','LostBoundsError']]);opt.getRange('AE11:AF40').formulas=Array.from({length:30},(_,i)=>{let r=i+11;return [`=ABS(I${r}-ROUND(I${r},0))`,`=MAX(0,L${r}-D${r},M${r}-E${r})`];});
fx(opt,'H6','=IF(AND(SUM(N11:N40)<=$B$5+0.000001,SUM(T11:T40)<=$D$5+0.000001,SUM(U11:U40)<=$D$5+0.000001,MAX(R11:S40)<0.000001,MIN(R11:S40)>-0.000001,MIN(I11:M40)>=0,MAX(AE11:AF40)<0.000001),"Feasible","RE-SOLVE")');
block(opt,'A80',[['Purchase used GBP',null],['Peak1 cube m3',null],['Peak2 cube m3',null]]);fx(opt,'B80','=SUM(N11:N40)');fx(opt,'B81','=SUM(T11:T40)');fx(opt,'B82','=SUM(U11:U40)');
// Full driver match: source decisions are only certified for their original simulated inputs.
block(opt,'A44',[['Driver changes','Per-SKU differences vs saved solve. Any nonzero value requires a new solve.']]);
opt.getRange('A46').write([['StockCode','DriverAbsDifference'],...d.codes.map(c=>[c,null])]);
opt.getRange('B47:B76').formulas=d.codes.map((c,i)=>{let r=i+11, k=i+20;return [`=ABS(B${r}-'08_SCENARIOS'!I${k})+ABS(F${r}-'08_SCENARIOS'!J${k})+ABS(C${r}-'08_SCENARIOS'!K${k})+ABS(H${r}-'08_SCENARIOS'!L${k})+ABS('06_INVENTORY'!C${r}-'08_SCENARIOS'!M${k})+ABS(G${r}-'08_SCENARIOS'!P${k})`];});
fx(opt,'B7',`=IF(AND(SUM(B47:B76)<0.000001,ABS(B5-${d.assumptions.budget})<0.000001,ABS(D5-${d.assumptions.capacity})<0.000001,F5=CHOOSE('08_SCENARIOS'!B4,1,1.35,1),H5=CHOOSE('08_SCENARIOS'!B4,1,1,2)),"Saved solve inputs match","INPUTS CHANGED: re-solve")`);
opt.getRange('I11:M40').format.fill=amber;opt.getRange('I11:M40').dataValidation={rule:{type:'decimal',operator:'greaterThanOrEqual',formula1:0}};
opt.getRange('B5').setNumberFormat(money);opt.getRange('B6').setNumberFormat(money);opt.getRange('D6').setNumberFormat(money);opt.getRange('F6').setNumberFormat('0.0%');opt.getRange('D5').setNumberFormat('0.000');opt.getRange('H1:H45').format.columnWidth=22;opt.getRange('B7').format.columnWidth=30;
for(const c of ['B','G','H','N','O','P','Q','AA','AD'])opt.getRange(`${c}11:${c}40`).setNumberFormat(money);
opt.getRange('R11:S40').conditionalFormats.addCustom('ABS(R11)>0.000001',{fill:'#FCE4E4',font:{color:'#AF3030'}});
const dash=s['09_EXECUTIVE_DASHBOARD'];title(dash,'INDUSTRIAL OPERATIONS INTELLIGENCE','Historical retail intelligence and simulated replenishment decisions. All financial values in GBP.','P');
dash.freezePanes.unfreeze();dash.getRange('A1:P64').format.fill='#101E31';dash.getRange('A1:P64').format.font={name:'Arial',size:10,color:'#EAF0F7'};dash.getRange('A2').format.font={name:'Arial',size:19,bold:true,color:'#FFFFFF'};dash.getRange('A3').format.font.color='#A8BDD5';dash.getRange('A1:P64').format.columnWidth=13;dash.getRange('A1:P64').format.rowHeight=23;
block(dash,'A5',[['Start month',1,null,'End month',13,null,'ABC-XYZ','All',null,'Product','All']]);
dash.getRange('B5').dataValidation={rule:{type:'whole',operator:'between',formula1:1,formula2:13}};dash.getRange('E5').dataValidation={rule:{type:'whole',operator:'between',formula1:1,formula2:13}};dash.getRange('H5').dataValidation={rule:{type:'list',values:['All','AX','AY','AZ','BX','BY','BZ','CX','CY','CZ','NN']}};dash.getRange('K5').dataValidation={rule:{type:'list',values:['All',...d.codes]}};
for(const a of ['B5','E5','H5','K5'])dash.getRange(a).format={fill:amber,font:{name:'Arial',color:navy,bold:true,size:11}};
val(dash,'A6','Month index: 1 = Dec 2010; 2 = Jan 2011; ...; 13 = Dec 2011 (partial). Start must not exceed end.');
function card(a,b,label,formula,format){dash.getRange(a).merge();val(dash,a.split(':')[0],label);dash.getRange(b).merge();fx(dash,b.split(':')[0],formula);dash.getRange(a).format.fill='#1A304B';dash.getRange(b).format.fill='#1A304B';dash.getRange(b).format.font={name:'Arial',size:21,bold:true,color:'#FFFFFF'};dash.getRange(b).setNumberFormat(format);}
card('A8:D8','A9:D10','NET REVENUE (selected scope)',`=SUMIFS(SalesSource[SelectedNetGBP],SalesSource[Class],IF($H$5="All","*",$H$5),SalesSource[StockCode],IF($K$5="All","*",$K$5))`,money);
card('F8:I8','F9:I10','ORDERS (date filter, all products)',`=SUMIFS('03_SALES_ANALYSIS'!E10:E22,'03_SALES_ANALYSIS'!G10:G22,1)`,'#,##0');
card('K8:N8','K9:N10','AOV (date filter, all products)',`=IF(F9=0,"n.a.",SUMIFS('03_SALES_ANALYSIS'!D10:D22,'03_SALES_ANALYSIS'!G10:G22,1)/F9)`,money);
card('A12:D12','A13:D14','GROSS SALES (date, all products)',`=SUMIFS('03_SALES_ANALYSIS'!B10:B22,'03_SALES_ANALYSIS'!G10:G22,1)`,money);
card('F12:I12','F13:I14','RETURNS / CREDITS (same scope)',`=SUMIFS('03_SALES_ANALYSIS'!C10:C22,'03_SALES_ANALYSIS'!G10:G22,1)`,money);
card('K12:N12','K13:N14','SIMULATED OPTIMIZATION SAVING',"='07_OPTIMIZATION'!F6",'0.0%');
val(dash,'A16','Portfolio composition and sales trend');
// Chart data lives below the visual area; all series are formula-linked.
block(dash,'A67',[['Month','NetGBP'],...d.months.map((m,i)=>[m,null])]);dash.getRange('B68:B80').formulas=d.months.map((m,i)=>[`=IF(AND(${i+1}>=$B$5,${i+1}<=$E$5),SUMIFS('01_DATA'!${col(7+i)}9:${col(7+i)}${pe},'01_DATA'!U9:U${pe},IF($H$5="All","*",$H$5),'01_DATA'!A9:A${pe},IF($K$5="All","*",$K$5)),0)`]);
block(dash,'D67',[['Class','Products'],...['AX','AY','AZ','BX','BY','BZ','CX','CY','CZ'].map(x=>[x,null])]);dash.getRange('E68:E76').formulas=Array.from({length:9},(_,i)=>[`=COUNTIFS('04_ABC_XYZ'!N9:N${ae},D${68+i})`]);
chart(dash,'line','A67:B80','Net revenue by month (GBP)','A18','I31',true);chart(dash,'bar','D67:E76','ABC-XYZ product counts (52-week scope)','J18','P31');
val(dash,'A32','Demand and replenishment');
block(dash,'G67',[['Week','Actual','MA7'],...Array.from({length:12},(_,i)=>['Test '+(i+1),null,null])]);dash.getRange('H68:I79').formulas=Array.from({length:12},(_,i)=>{let r=327+i*7;return [`=SUM('05_DEMAND_FORECAST'!B${r}:B${r+6})`,`=SUM('05_DEMAND_FORECAST'!C${r}:C${r+6})`];});
chart(dash,'line','G67:I79','Selected SKU actual vs MA7 (units/week)','A34','I47');
block(dash,'K67',[['Scenario','Baseline','Optimized'],...d.scenarios.map(x=>[x.name,null,null])]);dash.getRange('L68:M70').formulas=Array.from({length:3},(_,i)=>[`='08_SCENARIOS'!G${11+i}`,`='08_SCENARIOS'!H${11+i}`]);const scChart=chart(dash,'bar','K67:M70','Saved scenario costs (GBP)','J34','P47',true);scChart.yAxis={numberFormatCode:'"£"0,"k"',numberFormatSourceLinked:false,textStyle:{typeface:'Arial',fontSize:10}};
block(dash,'A49',[['INVENTORY HEALTH',null,null,null,'ACTIVE OPTIMIZATION',null,null,null,'TOP 5 ALL-TIME GROSS PRODUCTS'],['Below ROP',null,null,null,'Scenario',null,null,null,'StockCode','Period net GBP'],['Annual carry GBP',null,null,null,'Total cost GBP',null,null,null],['Model status',null,null,null,'Unmet units',null,null,null],['Inputs',null,null,null,'Peak capacity m3',null,null,null],['Simulation','Cost, stock and capacity inputs',null,null,'Purchase GBP',null,null,null]]);
fx(dash,'B50','=COUNTIFS(InventoryPolicy[Health],"Below ROP")');fx(dash,'B51','=SUM(InventoryPolicy[AnnualCarryGBP])');fx(dash,'B52',"='07_OPTIMIZATION'!H6");fx(dash,'B53',"='07_OPTIMIZATION'!B7");fx(dash,'F50',"='08_SCENARIOS'!B6");fx(dash,'F51',"='07_OPTIMIZATION'!B6");fx(dash,'F52',"=SUM('07_OPTIMIZATION'!L11:M40)");fx(dash,'F53',"=MAX(SUM('07_OPTIMIZATION'!T11:T40),SUM('07_OPTIMIZATION'!U11:U40))");fx(dash,'F54',"=SUM('07_OPTIMIZATION'!N11:N40)");
val(dash,'I49','TOP 5 ALL-TIME NET PRODUCTS');const topProducts=d.products.filter(x=>x[5]===1).sort((a,b)=>b[4]-a[4]).slice(0,5);for(let i=0;i<5;i++){let r=d.products.findIndex(x=>x[0]===topProducts[i][0])+9;fx(dash,`I${51+i}`,`='01_DATA'!A${r}`);fx(dash,`J${51+i}`,`='01_DATA'!T${r}`);}dash.getRange('J51:J55').setNumberFormat(money);dash.getRange('B51').setNumberFormat(money);dash.getRange('F51').setNumberFormat(money);dash.getRange('F54').setNumberFormat(money);dash.getRange('F53').setNumberFormat('0.000');dash.getRange('F50:H50').merge();dash.getRange('B53:D53').merge();dash.getRange('B53').format.font.size=9;
val(dash,'A58','Order count / AOV apply only the date filter. Product / class filters apply net revenue and the monthly sales chart.');
val(dash,'A59','Forecast chart uses the selected product (or first training-selected SKU for All). Top 5 ranking is fixed all-time.');
val(dash,'A60','Scenario chart contains saved simulations. Active model costs and feasibility update; a new optimum requires a solve.');
val(dash,'A61','Native Power Query, DAX, pivots, slicers and Solver are integration deliverables, not embedded components.');
// Requested modern formula examples: real formulas, isolated from core calculations.
val(inv,'A48','Reorder candidates (FILTER, Microsoft 365)');fx(inv,'A49','=_xlfn._xlws.FILTER(A11:A40,L11:L40<K11:K40,"None")');
val(opt,'D44','Budget remaining (LET)');fx(opt,'E44','=_xlfn.LET(_xlpm.budget,$B$5,_xlpm.spend,SUM(N11:N40),_xlpm.budget-_xlpm.spend)');opt.getRange('E44').setNumberFormat(money);
block(abc,'Q8',[['ProductRank','CumulativeShare'],...[1,10,25,50,100,200,500,1000,2000,3000,d.audit.planning_products].map(x=>[x,null])]);abc.getRange('R9:R19').formulas=Array.from({length:11},(_,i)=>[`=INDEX(J9:J${ae},Q${i+9},1)+INDEX(I9:I${ae},Q${i+9},1)`]);abc.getRange('R9:R19').setNumberFormat('0.0%');const pareto=chart(abc,'line','Q8:R19','Revenue concentration at selected ranks','Q22','AC39');pareto.yAxis={numberFormatCode:'0%',numberFormatSourceLinked:false,textStyle:{typeface:'Arial',fontSize:10}};
const checks=s['10_VALIDATION'];title(checks,'Validation and reconciliation','PASS reflects executed checks. Desktop Excel and native integration tests remain NOT TESTED.','H');
const cr=[
 ['Financial net total',null,d.audit.net_gbp,null,'GBP difference < 0.000001'],
 ['Gross less returns',null,d.audit.net_gbp,null,'Gross - credits = net'],
 ['Order count',null,d.audit.orders,null,'Distinct paid sale invoices'],
 ['Data rows accepted',d.audit.accepted_rows,d.audit.accepted_rows,'PASS','Python row-level audit'],
 ['Stock balance residual',null,0,null,'Two periods; all 30 SKUs'],
 ['Budget used',null,null,null,'Active scenario'],
 ['Peak stock cube',null,null,null,'Both receipt-period peaks'],
 ['Baseline feasibility',null,null,null,'Budget and peak cube'],
 ['Optimization saving',null,null,null,'Same scenario / same constraints'],
 ['Forecast leakage','No future inputs','Temporal split','PASS','Training selection, validation method choice, held-out test'],
 ['SciPy solves','3 scenarios','Optimal','PASS','MIP gap and constraint residuals in analysis.json'],
 ['Desktop Excel','Not available','Native application','NOT TESTED','Open workbook in Microsoft 365 and follow integration guide'],
 ['Power Query / DAX','External code','Not embedded','NOT TESTED','Run integration in Excel Desktop'],
 ['Pivot / slicer / Solver','Integration guide','Not embedded','NOT TESTED','Native execution still required']
];table(checks,8,['Check','Observed','Reference','Result','Evidence'],cr,'ValidationChecks');checks.getRange('A1:A45').format.columnWidth=30;checks.getRange('B1:C45').format.columnWidth=25;checks.getRange('E1:E45').format.columnWidth=85;
fx(checks,'B9','=SUM(SalesSource[NetGBP])');fx(checks,'D9','=IF(ABS(B9-C9)<0.000001,"PASS","FAIL")');fx(checks,'B10','=SUM(SalesSource[GrossGBP])-SUM(SalesSource[ReturnsGBP])');fx(checks,'D10','=IF(ABS(B10-C10)<0.000001,"PASS","FAIL")');fx(checks,'B11','=SUM(MonthlySales[Orders])');fx(checks,'D11','=IF(B11=C11,"PASS","FAIL")');
fx(checks,'B13',"=MAX(MAX('07_OPTIMIZATION'!R11:S40),-MIN('07_OPTIMIZATION'!R11:S40))");fx(checks,'D13','=IF(B13<0.000001,"PASS","FAIL")');fx(checks,'B14',"=SUM('07_OPTIMIZATION'!N11:N40)");fx(checks,'C14',"='07_OPTIMIZATION'!B5");fx(checks,'D14','=IF(B14<=C14+0.000001,"PASS","FAIL")');fx(checks,'B15',"=MAX(SUM('07_OPTIMIZATION'!T11:T40),SUM('07_OPTIMIZATION'!U11:U40))");fx(checks,'C15',"='07_OPTIMIZATION'!D5");fx(checks,'D15','=IF(B15<=C15+0.000001,"PASS","FAIL")');fx(checks,'B16',"=SUM('07_OPTIMIZATION'!AD11:AD40)");fx(checks,'C16',"='07_OPTIMIZATION'!B5");fx(checks,'D16',"=IF(AND(B16<=C16+0.000001,SUM('07_OPTIMIZATION'!AB11:AB40)<='07_OPTIMIZATION'!D5+0.000001,SUM('07_OPTIMIZATION'!AC11:AC40)<='07_OPTIMIZATION'!D5+0.000001),\"PASS\",\"FAIL\")");fx(checks,'B17',"='07_OPTIMIZATION'!B6");fx(checks,'C17',"='07_OPTIMIZATION'!D6");fx(checks,'D17','=IF(B17<=C17+0.000001,"PASS","FAIL")');
checks.getRange('D9:D22').conditionalFormats.add('containsText',{text:'FAIL',format:{fill:'#FCE4E4',font:{color:'#AF3030',bold:true}}});
console.log('BUILD complete; calculating');wb.recalculate();
let modern={filter:inv.getRange('A49').values,let:opt.getRange('E44').values};console.log('MODERN',JSON.stringify(modern));
// If a runtime cannot evaluate a requested optional formula, keep the equivalent workflow usable and document it.
if(JSON.stringify(modern.filter).includes('#')){val(inv,'A49','FILTER unavailable in authoring engine; use InventoryPolicy table filter: Health = Below ROP.');}
if(JSON.stringify(modern.let).includes('#')){fx(opt,'E44','=B5-SUM(N11:N40)');}
wb.recalculate();
const tests=[];
function assertClose(name,actual,expected,tol=1e-5){let passed=typeof actual==='number' && Math.abs(actual-expected)<tol;tests.push({name,actual,expected,passed});if(!passed)throw new Error(name+': '+actual+' != '+expected);}
assertClose('net reconciliation',checks.getRange('B9').values[0][0],d.audit.net_gbp);
assertClose('normal cost',opt.getRange('B6').values[0][0],d.scenarios[0].optimized.total);
for(let i=1;i<=3;i++){val(scenario,'B4',i);wb.recalculate();assertClose('scenario '+i+' optimized',opt.getRange('B6').values[0][0],d.scenarios[i-1].optimized.total);assertClose('scenario '+i+' baseline',opt.getRange('D6').values[0][0],d.scenarios[i-1].baseline.total);if(opt.getRange('H6').values[0][0]!=='Feasible')throw Error('scenario infeasible');}
val(scenario,'B4',1);
val(dash,'B5',2);val(dash,'E5',2);wb.recalculate();assertClose('month filter',dash.getRange('A9').values[0][0],d.monthly[1][3]);
val(dash,'B5',1);val(dash,'E5',13);val(dash,'K5',d.codes[1]);wb.recalculate();assertClose('product filter',dash.getRange('A9').values[0][0],d.products.find(x=>x[0]===d.codes[1])[4]);
val(dash,'K5','All');val(dash,'H5','AX');wb.recalculate();const ax=d.abc.filter(x=>x[10]==='AX').map(x=>x[0]);assertClose('class filter',dash.getRange('A9').values[0][0],d.products.filter(x=>ax.includes(x[0])).reduce((a,x)=>a+x[4],0));val(dash,'H5','All');
const oldCost=inv.getRange('B5').values[0][0];val(inv,'B5',.6);wb.recalculate();if(opt.getRange('B7').values[0][0]!=='INPUTS CHANGED: re-solve')throw Error('stale guard failed');tests.push({name:'input staleness guard',passed:true});val(inv,'B5',oldCost);
const before=fore.getRange('N47').values[0][0];val(fore,'D5',.5);wb.recalculate();tests.push({name:'SES alpha recalculation',passed:fore.getRange('N47').values[0][0]!==before});val(fore,'D5',.3);
wb.recalculate();
const errors=await wb.inspect({kind:'match',searchTerm:'#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A|#NUM!|#NULL!|#SPILL!|#CALC!',options:{useRegex:true,maxResults:100},maxChars:4000});await fs.writeFile(path.join(out,'formula_scan.ndjson'),errors.ndjson);
console.log('ERROR SCAN',errors.ndjson);
await fs.writeFile(path.join(out,'workbook_tests.json'),JSON.stringify({modern,tests},null,2));
for(const n of names){const r=n==='09_EXECUTIVE_DASHBOARD'?'A1:P64':n==='00_README'?'A1:D22':n==='07_OPTIMIZATION'?'A1:L17':'A1:L16';try{const png=await wb.render({sheetName:n,range:r,scale:n==='09_EXECUTIVE_DASHBOARD'?1.5:1,format:'png'});await fs.writeFile(path.join(out,n+'.png'),new Uint8Array(await png.arrayBuffer()));}catch(e){console.log('RENDER',n,e.message);}}
const saved=await SpreadsheetFile.exportXlsx(wb);await saved.save(path.join(out,'Industrial_Operations_Intelligence.xlsx'));
console.log('EXPORTED',path.join(out,'Industrial_Operations_Intelligence.xlsx'));
