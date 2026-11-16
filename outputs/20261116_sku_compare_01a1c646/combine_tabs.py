"""Merge two existing image-bearing worksheets without altering native content.

Artifact Tool has no worksheet-copy API, and range copying cannot preserve the
imported hyperlinks. Transfer the OOXML parts intact and remap shared resources.
"""
from pathlib import Path, PurePosixPath
from copy import deepcopy, copy as copy_style
import json
import posixpath
import zipfile
import xml.etree.ElementTree as ET
import openpyxl

OUT=Path(__file__).parent
FIRST=OUT/'Cady60退货翻新_新旧SKU贴标清单_含白底图V1.xlsx'
SECOND=OUT/'2026-11-05退货翻新_新旧SKU对照_含白底图V1.xlsx'
TARGET=OUT/'退货翻新新旧SKU对照_第一批第二批_含白底图V1.xlsx'
S='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
R='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
P='http://schemas.openxmlformats.org/package/2006/relationships'
C='http://schemas.openxmlformats.org/package/2006/content-types'
ET.register_namespace('r',R)

def read_package(file):
    with zipfile.ZipFile(file) as z:return {n:z.read(n) for n in z.namelist()}

def xml(root):
    # OPC readers expect the package roots in their default namespaces.
    if root.tag.startswith('{'):ET.register_namespace('',root.tag[1:].split('}',1)[0])
    return ET.tostring(root,encoding='utf-8',xml_declaration=True)

a=read_package(FIRST);b=read_package(SECOND)
styles_a=ET.fromstring(a['xl/styles.xml']);styles_b=ET.fromstring(b['xl/styles.xml'])
if a['xl/theme/theme1.xml']!=b['xl/theme/theme1.xml']:
    # Batch two uses explicit RGB colors and font names, so its theme is unused.
    assert all('theme' not in e.attrib and not e.tag.endswith('}scheme') for e in styles_b.iter())
    drawing=ET.fromstring(b['xl/drawings/drawing1.xml'])
    assert all(not e.tag.endswith('}schemeClr') for e in drawing.iter())
offset={}
for name in ('fonts','fills','borders','cellStyleXfs','cellXfs','dxfs'):
    one=styles_a.find(f'{{{S}}}{name}')
    offset[name]=len(one) if one is not None else 0

num_a=styles_a.find(f'{{{S}}}numFmts');num_b=styles_b.find(f'{{{S}}}numFmts')
if num_a is None:
    num_a=ET.Element(f'{{{S}}}numFmts');styles_a.insert(0,num_a)
formats={n.get('formatCode'):int(n.get('numFmtId')) for n in num_a}
next_id=max([163]+list(formats.values()))+1
num_map={}
for n in num_b or []:
    old=int(n.get('numFmtId'));code=n.get('formatCode')
    if code not in formats:
        copy=deepcopy(n);copy.set('numFmtId',str(next_id));num_a.append(copy);formats[code]=next_id;next_id+=1
    num_map[old]=formats[code]
num_a.set('count',str(len(num_a)))

for name in ('fonts','fills','borders','cellStyleXfs','cellXfs','dxfs'):
    src=styles_b.find(f'{{{S}}}{name}')
    if src is None:continue
    dest=styles_a.find(f'{{{S}}}{name}')
    if dest is None:dest=ET.SubElement(styles_a,f'{{{S}}}{name}')
    for entry in src:
        entry=deepcopy(entry)
        if name in ('cellStyleXfs','cellXfs'):
            for attr,collection in (('fontId','fonts'),('fillId','fills'),('borderId','borders'),('xfId','cellStyleXfs')):
                if attr in entry.attrib:entry.set(attr,str(int(entry.get(attr))+offset[collection]))
            if 'numFmtId' in entry.attrib:entry.set('numFmtId',str(num_map.get(int(entry.get('numFmtId')),int(entry.get('numFmtId')))))
        dest.append(entry)
    dest.set('count',str(len(dest)))

named_a=styles_a.find(f'{{{S}}}cellStyles');named_b=styles_b.find(f'{{{S}}}cellStyles')
names={x.get('name') for x in named_a}
for item in named_b or []:
    if item.get('name') not in names:
        item=deepcopy(item);item.set('xfId',str(int(item.get('xfId'))+offset['cellStyleXfs']));named_a.append(item);names.add(item.get('name'))
named_a.set('count',str(len(named_a)))
a['xl/styles.xml']=xml(styles_a)

strings_a=ET.fromstring(a['xl/sharedStrings.xml']);strings_b=ET.fromstring(b['xl/sharedStrings.xml'])
string_offset=len(strings_a)
for item in strings_b:strings_a.append(deepcopy(item))
strings_a.set('uniqueCount',str(len(strings_a)))
strings_a.set('count',str(int(strings_a.get('count','0'))+int(strings_b.get('count','0'))))
a['xl/sharedStrings.xml']=xml(strings_a)

second_sheet=ET.fromstring(b['xl/worksheets/sheet1.xml'])
for cell in second_sheet.iter(f'{{{S}}}c'):
    if 's' in cell.attrib:cell.set('s',str(int(cell.get('s'))+offset['cellXfs']))
    if cell.get('t')=='s':
        value=cell.find(f'{{{S}}}v');value.text=str(int(value.text)+string_offset)
for row in second_sheet.iter(f'{{{S}}}row'):
    if 's' in row.attrib:row.set('s',str(int(row.get('s'))+offset['cellXfs']))
for column in second_sheet.iter(f'{{{S}}}col'):
    if 'style' in column.attrib:column.set('style',str(int(column.get('style'))+offset['cellXfs']))
for rule in second_sheet.iter(f'{{{S}}}cfRule'):
    if 'dxfId' in rule.attrib:rule.set('dxfId',str(int(rule.get('dxfId'))+offset['dxfs']))
a['xl/worksheets/sheet2.xml']=xml(second_sheet)

second_rels=ET.fromstring(b['xl/worksheets/_rels/sheet1.xml.rels'])
for rel in second_rels:
    if rel.get('Type')==R+'/drawing':rel.set('Target','../drawings/drawing2.xml')
a['xl/worksheets/_rels/sheet2.xml.rels']=xml(second_rels)
a['xl/drawings/drawing2.xml']=b['xl/drawings/drawing1.xml']
drawing_rels=ET.fromstring(b['xl/drawings/_rels/drawing1.xml.rels'])
image_parts=[]
for rel in drawing_rels:
    assert rel.get('Type')==R+'/image'
    source_path=posixpath.normpath(posixpath.join('xl/drawings',rel.get('Target'))).lstrip('/')
    dest_path='xl/media/second_'+PurePosixPath(source_path).name
    if dest_path in a:assert a[dest_path]==b[source_path]
    else:a[dest_path]=b[source_path]
    image_parts.append((source_path,dest_path))
    rel.set('Target','../media/'+PurePosixPath(dest_path).name)
a['xl/drawings/_rels/drawing2.xml.rels']=xml(drawing_rels)

workbook=ET.fromstring(a['xl/workbook.xml'])
sheets=workbook.find(f'{{{S}}}sheets')
assert len(sheets)==2
for item,name in zip(sheets,('第一批','第二批')):
    item.set('name',name);item.attrib.pop('state',None)
for view in workbook.findall(f'{{{S}}}bookViews/{{{S}}}workbookView'):view.set('activeTab','0')
assert workbook.find(f'{{{S}}}definedNames') is None or len(workbook.find(f'{{{S}}}definedNames'))==0
a['xl/workbook.xml']=xml(workbook)

types=ET.fromstring(a['[Content_Types].xml'])
ET.SubElement(types,f'{{{C}}}Override',{'PartName':'/xl/drawings/drawing2.xml','ContentType':'application/vnd.openxmlformats-officedocument.drawing+xml'})
defaults={x.get('Extension') for x in types if x.tag.endswith('Default')}
for item in ET.fromstring(b['[Content_Types].xml']):
    if item.tag.endswith('Default') and item.get('Extension') not in defaults:types.append(deepcopy(item));defaults.add(item.get('Extension'))
a['[Content_Types].xml']=xml(types)

# The two data sheets are the requested tabs; source files retain their notes tabs.
if 'docProps/app.xml' in a:
    app=ET.fromstring(a['docProps/app.xml'])
    V='http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes'
    titles=next((e for e in app if e.tag.endswith('TitlesOfParts')),None)
    if titles is not None:
        vector=titles.find(f'{{{V}}}vector')
        if vector is not None:
            for entry,name in zip(vector,('第一批','第二批')):entry.text=name
    a['docProps/app.xml']=xml(app)

for part,payload in list(a.items()):
    if part.endswith(('.xml','.rels')):
        root=ET.fromstring(payload)
        if root.tag.startswith(tuple('{'+n+'}' for n in (S,P,C))):a[part]=xml(root)
with zipfile.ZipFile(TARGET,'w',compression=zipfile.ZIP_DEFLATED) as z:
    for name,payload in a.items():z.writestr(name,payload)
with zipfile.ZipFile(TARGET) as z:assert z.testzip() is None

combined=openpyxl.load_workbook(TARGET,data_only=False)
assert combined.sheetnames==['第一批','第二批']
results=[]
for file,label,expected_images in ((FIRST,'第一批',80),(SECOND,'第二批',28)):
    original=openpyxl.load_workbook(file,data_only=False)
    old=original['仓库贴标清单'];new=combined[label]
    assert old.max_row==new.max_row and old.max_column==new.max_column
    for row in old:
        for cell in row:
            other=new.cell(cell.row,cell.column)
            assert cell.value==other.value,(label,cell.coordinate,cell.value,other.value)
            assert cell.number_format==other.number_format,(label,cell.coordinate,'number format')
            assert all(copy_style(getattr(cell,attr))==copy_style(getattr(other,attr)) for attr in ('font','fill','border','alignment')),(label,cell.coordinate,'style')
            assert (cell.hyperlink.target if cell.hyperlink else None)==(other.hyperlink.target if other.hyperlink else None),(label,cell.coordinate,'hyperlink')
    assert len(old._images)==len(new._images)==expected_images
    assert [(im.anchor._from.row,im.anchor._from.col) for im in old._images]==[(im.anchor._from.row,im.anchor._from.col) for im in new._images]
    assert old.freeze_panes==new.freeze_panes
    results.append({'tab':label,'data_rows':old.max_row-2,'pictures':len(new._images)})
    original.close()
cached=openpyxl.load_workbook(TARGET,data_only=True)
assert cached['第二批']['D31'].value==289
cached.close();combined.close()
(OUT/'combined-verification.json').write_text(json.dumps(results,ensure_ascii=False,indent=2))
print(json.dumps({'output':str(TARGET),'tabs':results,'bytes':TARGET.stat().st_size},ensure_ascii=False))
