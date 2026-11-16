"""Preserve native hyperlinks unsupported by Artifact Tool range copying, then verify."""
from pathlib import Path
from copy import deepcopy
import json
import re
import zipfile
import xml.etree.ElementTree as ET
import openpyxl

OUT=Path(__file__).parent
DATA=json.loads((OUT/'data.json').read_text())
S='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
R='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
P='http://schemas.openxmlformats.org/package/2006/relationships'
LINKTYPE=R+'/hyperlink'
ET.register_namespace('r',R)

def col_index(ref):
    letters=re.match(r'[A-Z]+',ref).group()
    n=0
    for c in letters:n=n*26+ord(c)-64
    return n

def restore_links(file,rows,source=False):
    with zipfile.ZipFile(file) as z:parts={n:z.read(n) for n in z.namelist()}
    sheet=ET.fromstring(parts['xl/worksheets/sheet1.xml'])
    for old in sheet.findall(f'{{{S}}}hyperlinks'):sheet.remove(old)
    relpath='xl/worksheets/_rels/sheet1.xml.rels'
    rels=ET.fromstring(parts[relpath]) if relpath in parts else ET.Element(f'{{{P}}}Relationships')
    for rel in list(rels):
        if rel.get('Type')==LINKTYPE:rels.remove(rel)
    links=ET.Element(f'{{{S}}}hyperlinks')
    targets={}
    if source:
        with zipfile.ZipFile(DATA['attachment']) as original:
            original_sheet=ET.fromstring(original.read('xl/worksheets/sheet1.xml'))
            original_rels=ET.fromstring(original.read(relpath))
            byid={e.get('Id'):e for e in original_rels}
            for e in original_sheet.findall(f'{{{S}}}hyperlinks/{{{S}}}hyperlink'):
                assert e.get('ref','').startswith('H'),e.attrib
                targets[int(e.get('ref')[1:])]=byid[e.get(f'{{{R}}}id')].get('Target')
    else:
        targets={i+2:r['values'][7] for i,r in enumerate(rows) if r['values'][7]}
    for number,target in targets.items():
        rid=f'rIdSkuHyperlink{number}'
        ET.SubElement(rels,f'{{{P}}}Relationship',{'Id':rid,'Type':LINKTYPE,'Target':target,'TargetMode':'External'})
        ET.SubElement(links,f'{{{S}}}hyperlink',{'ref':f'I{number}',f'{{{R}}}id':rid})
    insert_before={'printOptions','pageMargins','pageSetup','headerFooter','rowBreaks','colBreaks','customProperties','cellWatches','ignoredErrors','smartTags','drawing','legacyDrawing','legacyDrawingHF','picture','oleObjects','controls','webPublishItems','tableParts','extLst'}
    index=next((i for i,e in enumerate(sheet) if e.tag.rsplit('}',1)[-1] in insert_before),len(sheet))
    sheet.insert(index,links)
    if source:
        # Discard empty temporary formatting cells created during the style shift.
        for row in sheet.findall(f'{{{S}}}sheetData/{{{S}}}row'):
            for cell in list(row):
                if col_index(cell.get('r'))>11:
                    assert not any(e.tag.rsplit('}',1)[-1] in ('v','f','is') and (e.text or list(e)) for e in cell)
                    row.remove(cell)
            row.attrib.pop('spans',None)
        dim=sheet.find(f'{{{S}}}dimension')
        if dim is not None:dim.set('ref','A1:K82')
    parts['xl/worksheets/sheet1.xml']=ET.tostring(sheet,encoding='utf-8',xml_declaration=True)
    parts[relpath]=ET.tostring(rels,encoding='utf-8',xml_declaration=True)
    temp=file.with_suffix('.native.xlsx')
    with zipfile.ZipFile(temp,'w',compression=zipfile.ZIP_DEFLATED) as z:
        for name,payload in parts.items():z.writestr(name,payload)
    temp.replace(file)
    return targets

files=[('cady','Cady60退货翻新_新旧SKU贴标清单_含白底图V1.xlsx'),('nov5','2026-11-05退货翻新_新旧SKU对照_含白底图V1.xlsx')]
results=[]
for key,name in files:
    p=OUT/name;rows=DATA[key]['rows']
    targets=restore_links(p,rows,source=key=='cady')
    with zipfile.ZipFile(p) as z:assert z.testzip() is None
    w=openpyxl.load_workbook(p,data_only=False)
    assert w.sheetnames==['仓库贴标清单','整理说明']
    s=w['仓库贴标清单']
    assert s.cell(1,1).value=='商品白底图'
    assert s.cell(1,2).value=='新SKU' and s.cell(1,3).value=='对应旧SKU'
    for number,record in enumerate(rows,2):
        for col,expected in enumerate(record['values'],2):
            actual=s.cell(number,col).value
            assert (actual if actual is not None else '')==(expected if expected is not None else ''),(key,number,col,actual,expected)
        sku=s.cell(number,2).value
        if sku:assert not re.search(r'[\u3400-\u4dbf\u4e00-\u9fff\U00020000-\U0003134f]',sku),sku
    expected_images={i+1 for i,r in enumerate(rows) if r.get('thumbnail')}
    assert len(s._images)==len(expected_images)
    assert {(im.anchor._from.col,im.anchor._from.row) for im in s._images}=={(0,i) for i in expected_images}
    for number,target in targets.items():assert s.cell(number,9).hyperlink.target==target
    assert all(s.cell(i,8).hyperlink is None for i in range(2,len(rows)+2))
    if key=='cady':
        assert s.max_column==11 and s.cell(82,4).value==453
        original=openpyxl.load_workbook(DATA['attachment'],data_only=False)
        for row in range(1,10):
            for col in (1,2):assert w['整理说明'].cell(row,col).value==original['整理说明'].cell(row,col).value
        original.close()
    else:
        assert s.cell(31,4).value=='=SUM(D2:D30)'
        cached=openpyxl.load_workbook(p,data_only=True)
        assert cached['仓库贴标清单'].cell(31,4).value==sum(r['values'][2] for r in rows)==289
        cached.close()
    results.append({'file':str(p),'rows':len(rows),'embedded_images':len(s._images),'links':len(targets),'bytes':p.stat().st_size})
    w.close()
(OUT/'verification.json').write_text(json.dumps(results,ensure_ascii=False,indent=2))
print(json.dumps(results,ensure_ascii=False))
