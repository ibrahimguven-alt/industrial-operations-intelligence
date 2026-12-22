import fs from 'node:fs/promises';
import path from 'node:path';
import {fileURLToPath} from 'node:url';
import {FileBlob, SpreadsheetFile} from '@oai/artifact-tool';
const root=process.env.IOI_PROJECT_ROOT || path.resolve(path.dirname(fileURLToPath(import.meta.url)),'..');
const out=path.join(root,'outputs');
const d=JSON.parse(await fs.readFile(path.join(out,'analysis.json'),'utf8'));
const wb=await SpreadsheetFile.importXlsx(await FileBlob.load(path.join(out,'Industrial_Operations_Intelligence.xlsx')));
console.log('Imported existing workbook');
const dash=wb.worksheets.getItem('09_EXECUTIVE_DASHBOARD');
const opt=wb.worksheets.getItem('07_OPTIMIZATION');
const inv=wb.worksheets.getItem('06_INVENTORY');
const scenario=wb.worksheets.getItem('08_SCENARIOS');
const read=wb.worksheets.getItem('00_README');
const data=wb.worksheets.getItem('01_DATA');
function val(sh,a,v){sh.getRange(a).values=[[v]];}
function fx(sh,a,f){sh.getRange(a).formulas=[[f]];}
const tests=[];
function check(name,ok,detail=''){tests.push({name,passed:!!ok,detail});if(!ok)throw Error(name+': '+detail);}
function close(name,actual,expected){check(name,Math.abs(actual-expected)<1e-6,`${actual} vs ${expected}`);}
// Invalid month order must not silently reverse an INDEX range and sum all months.
data.getRange(`T9:T${8+d.products.length}`).formulas=d.products.map((p,i)=>{const r=i+9;return [`=IF('09_EXECUTIVE_DASHBOARD'!$B$5>'09_EXECUTIVE_DASHBOARD'!$E$5,0,SUM(INDEX(G${r}:S${r},1,'09_EXECUTIVE_DASHBOARD'!$B$5):INDEX(G${r}:S${r},1,'09_EXECUTIVE_DASHBOARD'!$E$5)))`];});
fx(dash,'A9','=IF($B$5>$E$5,"Check dates",SUMIFS(SalesSource[SelectedNetGBP],SalesSource[Class],IF($H$5="All","*",$H$5),SalesSource[StockCode],IF($K$5="All","*",$K$5)))');
fx(dash,'A6','=IF($B$5>$E$5,"INVALID DATE RANGE: start month must not exceed end month.","Month index: 1 = Dec 2010; 2 = Jan 2011; ...; 13 = Dec 2011 (partial).")');
for(const a of ['B5','E5'])dash.getRange(a).conditionalFormats.addCustom('$B$5>$E$5',{fill:'#FCE4E4',font:{color:'#AF3030'}});
// Filter once and sort once. Helpers are inspectable below the chart sources.
const last=83+d.products.length;
dash.getRange('S82:U82').values=[['StockCode','SelectedNetGBP','Eligible']];
dash.getRange(`S84:U${last}`).formulas=d.products.map((p,i)=>{const r=i+9;return [
 `='01_DATA'!A${r}`,`='01_DATA'!T${r}`,
 `=IF(AND('01_DATA'!F${r}=1,'01_DATA'!T${r}>0,OR($H$5="All",'01_DATA'!U${r}=$H$5),OR($K$5="All",'01_DATA'!A${r}=$K$5)),1,0)`
];});
val(dash,'X82','Sorted eligible products (dynamic array)');
fx(dash,'X84',`=_xlfn._xlws.SORT(_xlfn._xlws.FILTER(S84:T${last},U84:U${last}=1,"No positive sales"),IF($U$81=0,1,2),-1)`);
// A one-cell empty FILTER result has no second column: guard by eligible count.
fx(dash,'U81',`=SUM(U84:U${last})`);
for(let i=0;i<5;i++){
 fx(dash,`I${51+i}`,`=IF($U$81<${i+1},"",INDEX($X$84:$Y$${last},${i+1},1))`);
 fx(dash,`J${51+i}`,`=IF($U$81<${i+1},"",INDEX($X$84:$Y$${last},${i+1},2))`);
}
val(dash,'I49','TOP 5 PRODUCTS (filters)');val(dash,'J50','Net GBP');
val(dash,'A59','Top 5: positive net merchandise sales under date, class and product filters. Forecast: selected SKU or first SKU.');
// Operational ratios belong in the optimization build, with source units visible.
opt.getRange('A84:B86').values=[['Unit fill rate (2 periods)',null],['Purchase / budget',null],['Peak receipt stock / capacity',null]];
fx(opt,'B84','=IF(SUM(D11:E40)=0,"n.a.",1-SUM(L11:M40)/SUM(D11:E40))');
fx(opt,'B85','=IF(B5=0,"n.a.",B80/B5)');
fx(opt,'B86','=IF(D5=0,"n.a.",MAX(B81:B82)/D5)');
opt.getRange('B84:B86').setNumberFormat('0.0%');
opt.getRange('A84:A86').format.columnWidth=32;
val(dash,'A55','Unit fill rate');fx(dash,'B55',"='07_OPTIMIZATION'!B84");
val(dash,'E55','Budget used');fx(dash,'F55',"='07_OPTIMIZATION'!B85");
val(dash,'E56','Capacity used');fx(dash,'F56',"='07_OPTIMIZATION'!B86");
dash.getRange('B55').setNumberFormat('0.0%');dash.getRange('F55:F56').setNumberFormat('0.0%');
fx(dash,'K13','=IF(AND(\'07_OPTIMIZATION\'!B7="Saved solve inputs match",\'07_OPTIMIZATION\'!H6="Feasible"),\'07_OPTIMIZATION\'!F6,"Re-solve")');
dash.getRange('K13:N14').conditionalFormats.add('containsText',{text:'Re-solve',format:{font:{color:'#F7B8B8'}}});
val(dash,'A60','Scenario chart: saved simulations. Saving card requires matching inputs and feasible decisions. Re-solve after edits.');
val(read,'A23','Modern Excel update');val(read,'B23','2026-10-10: live filtered Top 5, unit fill rate, budget/capacity usage and guarded savings.');
val(read,'A24','Desktop integration');val(read,'B24','Follow Modern_Excel_Setup_TR.md. Native PQ / DAX / Solver still require local integration and testing.');
read.getRange('A23:A24').format.font.bold=true;
const classMap=new Map(d.abc.map(x=>[x[0],x[10]]));
function expected(start,end,cls,code){return d.products.map(p=>({code:p[0],net:start>end?0:p.slice(6+start-1,6+end).reduce((a,x)=>a+x,0),eligible:p[5]===1&&(cls==='All'||(classMap.get(p[0])||'NN')===cls)&&(code==='All'||p[0]===code)})).filter(p=>p.eligible&&p.net>0).sort((a,b)=>b.net-a.net).slice(0,5);}
function topTest(name,start,end,cls='All',code='All'){
 val(dash,'B5',start);val(dash,'E5',end);val(dash,'H5',cls);val(dash,'K5',code);
 const ex=expected(start,end,cls,code),got=dash.getRange('I51:J55').values;
 for(let i=0;i<5;i++){if(i<ex.length){check(name+' SKU '+(i+1),String(got[i][0])===ex[i].code,JSON.stringify(got[i]));close(name+' revenue '+(i+1),got[i][1],ex[i].net);}else check(name+' empty '+(i+1),got[i][0]===''&&got[i][1]==='',JSON.stringify(got[i]));}
 console.log(name,JSON.stringify(got));
}
topTest('All-time',1,13);topTest('January',2,2);topTest('AX class',1,13,'AX');topTest('One SKU',1,13,'All',d.codes[1]);topTest('NN class',1,13,'NN');topTest('Reversed date',13,1);
check('Invalid date range visible',dash.getRange('A9').values[0][0]==='Check dates');
val(dash,'B5',1);val(dash,'E5',13);val(dash,'H5','All');val(dash,'K5','All');
for(let i=1;i<=3;i++){
 val(scenario,'B4',i);const sc=d.scenarios[i-1];
 close('Scenario '+i+' objective unchanged',opt.getRange('B6').values[0][0],sc.optimized.total);
 close('Scenario '+i+' saving',dash.getRange('K13').values[0][0],sc.saving);
 close('Scenario '+i+' unit fill',dash.getRange('B55').values[0][0],1-sc.optimized.unmet/(2*sc.demand.reduce((a,x)=>a+x,0)));
 close('Scenario '+i+' budget usage',dash.getRange('F55').values[0][0],sc.optimized.purchase/d.assumptions.budget);
 close('Scenario '+i+' capacity usage',dash.getRange('F56').values[0][0],sc.optimized.peak/d.assumptions.capacity);
}
val(scenario,'B4',1);const original=inv.getRange('B5').values[0][0];val(inv,'B5',.6);
check('Saving hidden after changed input',dash.getRange('K13').values[0][0]==='Re-solve');val(inv,'B5',original);
const oldQ=opt.getRange('I11').formulas[0][0];val(opt,'I11',-1);check('Saving hidden after infeasible decision',dash.getRange('K13').values[0][0]==='Re-solve');fx(opt,'I11',oldQ);
wb.recalculate();close('Financial net unchanged',dash.getRange('A9').values[0][0],d.audit.net_gbp);
const scan=await wb.inspect({kind:'match',searchTerm:'#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A|#NUM!|#NULL!|#SPILL!|#CALC!',options:{useRegex:true,maxResults:20},maxChars:2500});
const scanLines=scan.ndjson.trim()?scan.ndjson.trim().split('\n').map(x=>JSON.parse(x)):[];
check('No formula errors',scanLines.every(x=>x.kind==='notice'&&/matched 0 entries/.test(x.message)),scan.ndjson);
const finalTop=dash.getRange('I51:J55').values;
check('Final restored Top 5',String(finalTop[1][0])==='85123A'&&Math.abs(finalTop[1][1]-99790.93)<1e-6);
const png=await wb.render({sheetName:'09_EXECUTIVE_DASHBOARD',range:'A1:P64',scale:1.5,format:'png'});await fs.writeFile(path.join(out,'09_EXECUTIVE_DASHBOARD.png'),new Uint8Array(await png.arrayBuffer()));
await (await SpreadsheetFile.exportXlsx(wb)).save(path.join(out,'Industrial_Operations_Intelligence.xlsx'));
await fs.writeFile(path.join(out,'modern_excel_tests.json'),JSON.stringify({tests,passed:tests.filter(x=>x.passed).length,failed:0,nativeDesktopTested:false},null,2));
console.log('Updated workbook exported; tests:',tests.length);
