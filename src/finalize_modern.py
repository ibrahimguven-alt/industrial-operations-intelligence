"""Package the existing analysis with the modern Excel upgrade and its evidence."""
from pathlib import Path
import csv, json, zipfile, xml.etree.ElementTree as ET
R=Path(__file__).resolve().parents[1]; O=R/'outputs'
dictionary=O/'Data_Dictionary.csv'
with dictionary.open(encoding='utf-8-sig',newline='') as f: rows=list(csv.reader(f))
new=[
 ['UnitFillRate','model','decimal','ratio','1 - two-period lost units / two-period demand; quantity service, not order fill or service probability','simulated'],
 ['BudgetUtilization','model','decimal','ratio','Active order purchase GBP / active scenario budget GBP','simulated'],
 ['CapacityUtilization','model','decimal','ratio','Maximum receipt-time inventory volume / active scenario capacity','simulated'],
 ['Top5Filtered','dashboard','ranked list','SKU and GBP','Positive net merchandise sales descending within selected month range, class and product; dynamic FILTER/SORT','derived'],
 ['SavingDisplayGuard','dashboard','status','flag','Show saving only for feasible decisions with unchanged saved drivers; otherwise Re-solve','derived'],
 ['DateRangeGuard','dashboard','status','flag','Start > end month gives visible Check dates and no ranking; financial source selected totals zero','derived']
]
existing={r[0] for r in rows}; rows.extend(r for r in new if r[0] not in existing)
with dictionary.open('w',encoding='utf-8-sig',newline='') as f:csv.writer(f).writerows(rows)
ns={'s':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
with zipfile.ZipFile(O/'Industrial_Operations_Intelligence.xlsx') as z:
    assert z.testzip() is None
    sheet=ET.fromstring(z.read('xl/worksheets/sheet10.xml'))
    anchor=sheet.find(".//s:c[@r='X84']/s:f",ns)
    assert anchor is not None and 'SORT' in anchor.text and 'FILTER' in anchor.text
    assert anchor.attrib.get('t')=='array', 'Dynamic spill must export as array formula'
    cell=sheet.find(".//s:c[@r='X84']",ns)
    meta=[p for p in z.namelist() if p.startswith('xl/metadata') and p.endswith('.xml')]
    assert cell.attrib.get('cm') and any(b'XLDAPR' in z.read(p) and b'fDynamic="1"' in z.read(p) for p in meta), 'Native dynamic-array metadata missing'
    summary={'dynamic_array_anchor':anchor.text,'array_metadata':anchor.attrib,'native_dynamic_array_metadata_present':True,'workbook_size_bytes':(O/'Industrial_Operations_Intelligence.xlsx').stat().st_size,'native_desktop_tested':False}
(O/'modern_export_evidence.json').write_text(json.dumps(summary,indent=2))
archive=O/'Industrial_Operations_Intelligence_Full_Project.zip'
files=[R/'README.md',R/'requirements.txt',*sorted((R/'src').glob('*.py')),*sorted((R/'src').glob('*.mjs'))]
files.extend(R/'data'/n for n in ['Online Retail.xlsx','transactions_audited.csv.gz','forecast_backtest.csv.gz'])
files.extend(O/n for n in ['Industrial_Operations_Intelligence.xlsx','Technical_Documentation.md','Data_Dictionary.csv','Validation_Report.md','Portfolio_README.md','LinkedIn_Project_Presentation.pdf','Learning_Guide.md','Solver_Integration.md','PowerQuery_Clean.m','Measures.dax','Load_Solution.ts','Modern_Excel_Setup_TR.md','09_EXECUTIVE_DASHBOARD.png','analysis.json','audit.json','forecast_metrics.csv','workbook_tests.json','validation_results.json','modern_excel_tests.json','modern_export_evidence.json','visual_review.md'])
if (O/'modern_scope_evidence.json').exists():files.append(O/'modern_scope_evidence.json')
with zipfile.ZipFile(archive,'w',compression=zipfile.ZIP_DEFLATED,compresslevel=4) as z:
    for p in files: assert p.is_file(),p; z.write(p,p.relative_to(R))
    assert z.testzip() is None
print(json.dumps({'packaged_files':len(files),'zip_bytes':archive.stat().st_size,'spill_verified':True}))
