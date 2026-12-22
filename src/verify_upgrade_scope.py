"""Compare workbook formulas/constants against a pre-upgrade XLSX (read only)."""
import json,sys,zipfile,xml.etree.ElementTree as E
from pathlib import Path
N={'s':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
def load(p):
    out={}
    with zipfile.ZipFile(p) as z:
        assert z.testzip() is None
        shared=[]
        if 'xl/sharedStrings.xml' in z.namelist():
            shared=[''.join(x.itertext()) for x in E.fromstring(z.read('xl/sharedStrings.xml'))]
        book=E.fromstring(z.read('xl/workbook.xml'))
        names=[x.attrib['name'] for x in book.findall('s:sheets/s:sheet',N)]
        for i,name in enumerate(names,1):
            cells={}
            for c in E.fromstring(z.read(f'xl/worksheets/sheet{i}.xml')).findall('.//s:c',N):
                f=c.find('s:f',N)
                if f is not None: value=('formula',f.text)
                else:
                    v=c.findtext('s:v',namespaces=N);t=c.attrib.get('t','n')
                    if t=='s':value=('text',shared[int(v)])
                    elif t=='inlineStr':value=('text',''.join(c.find('s:is',N).itertext()))
                    elif v is None:continue
                    else:value=(t,v)
                cells[c.attrib['r']]=value
            out[name]=cells
        out['_tables']=sorted((E.fromstring(z.read(p)).attrib['name'],E.fromstring(z.read(p)).attrib['ref']) for p in z.namelist() if p.startswith('xl/tables/') and p.endswith('.xml'))
        out['_charts']=len([p for p in z.namelist() if '/charts/chart' in p and p.endswith('.xml')])
    return out
old,new=map(load,sys.argv[1:3]);assert old.keys()==new.keys()
allowed={'00_README','01_DATA','07_OPTIMIZATION','09_EXECUTIVE_DASHBOARD'}
changed={};unchanged=[]
for name in old:
    if name.startswith('_'):assert old[name]==new[name],name;continue
    diffs=[a for a in old[name].keys()|new[name].keys() if old[name].get(a)!=new[name].get(a)]
    changed[name]=len(diffs)
    if name not in allowed:assert not diffs,(name,diffs[:10]);unchanged.append(name)
    if name=='01_DATA':assert all(a.startswith('T') for a in diffs),diffs[:10]
    if name=='07_OPTIMIZATION':assert set(diffs)<=set(['A84','B84','A85','B85','A86','B86']),diffs[:10]
result={'passed':True,'changed_cells_by_sheet':changed,'unchanged_sheet_formulas_and_constants':unchanged,'tables_and_charts_preserved':True,'cached_calculation_values_excluded_from_comparison':True}
dest=Path(sys.argv[2]).parent/'modern_scope_evidence.json';dest.write_text(json.dumps(result,indent=2));print(json.dumps(result))
