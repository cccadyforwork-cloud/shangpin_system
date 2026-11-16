"""Only append one artifact-authored row/photo and extend the existing merchant merge."""
import hashlib
import html
import json
import posixpath
import re
import xml.etree.ElementTree as ET
from pathlib import Path
from zipfile import ZipFile

HERE=Path(__file__).resolve().parent
SOURCE=Path('/Users/cc/Desktop/圣诞总表.xlsx')
EXPECTED='3b19ba71635682ab5f164c78324e27fb02af5ef80e00daf649076f082d3feb40'
TARGET=HERE/'圣诞总表.xlsx'
S='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
D='http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
A='http://schemas.openxmlformats.org/drawingml/2006/main'
R='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
ET.register_namespace('xdr',D);ET.register_namespace('a',A);ET.register_namespace('r',R)

def values(z,part):
    strings=[]
    if 'xl/sharedStrings.xml' in z.namelist():strings=[''.join(si.itertext()) for si in ET.fromstring(z.read('xl/sharedStrings.xml'))]
    out={}
    for c in ET.fromstring(z.read(part)).findall(f'.//{{{S}}}sheetData/{{{S}}}row/{{{S}}}c'):
        if c.get('t')=='inlineStr':v=''.join(c.find(f'{{{S}}}is').itertext())
        else:
            node=c.find(f'{{{S}}}v');v=node.text if node is not None else None
            if c.get('t')=='s' and v is not None:v=strings[int(v)]
        out[c.get('r')]=v
    return out

assert hashlib.sha256(SOURCE.read_bytes()).hexdigest()==EXPECTED,'Source changed.'
with ZipFile(SOURCE) as source,ZipFile(HERE/'master_append_artifact.xlsx') as artifact:
    old_sheet=source.read('xl/worksheets/sheet1.xml').decode()
    tree=ET.fromstring(old_sheet)
    assert tree.find(f'{{{S}}}dimension').get('ref')=='A1:D33'
    old_values=values(source,'xl/worksheets/sheet1.xml')
    assert old_values['A32']=='桐乡市嘉何纺织有限公司'
    assert 'CA-SD-27' not in old_values.values()
    assert old_sheet.count('<mergeCell ref="A32:A33"/>')==1
    new_values=values(artifact,'xl/worksheets/sheet1.xml')
    assert [new_values.get(x+'34') for x in 'ABCD']==[None,None,'CA-SD-27','红底雪点松针长方桌布\n140×180cm']
    last=tree.find(f'{{{S}}}sheetData/{{{S}}}row[@r="33"]')
    styles={re.match('[A-Z]+',c.get('r')).group():c.get('s') for c in last}
    cells=[]
    for col in 'ABCD':
        v=new_values.get(col+'34');ref=col+'34';style=styles[col]
        cells.append(f'<c r="{ref}" s="{style}"/>' if v is None else f'<c r="{ref}" s="{style}" t="inlineStr"><is><t xml:space="preserve">{html.escape(v,quote=False)}</t></is></c>')
    row='<row r="34" ht="99" customHeight="1" spans="1:4">'+''.join(cells)+'</row>'
    new_sheet=old_sheet.replace('ref="A1:D33"','ref="A1:D34"',1).replace('</sheetData>',row+'</sheetData>',1).replace('<mergeCell ref="A32:A33"/>','<mergeCell ref="A32:A34"/>',1)

    old_draw=source.read('xl/drawings/drawing1.xml').decode()
    old_anchors=ET.fromstring(old_draw);assert len(old_anchors)==32
    old_rels=source.read('xl/drawings/_rels/drawing1.xml.rels').decode()
    rid='rId'+str(max(int(x) for x in re.findall('Id="rId(\\d+)"',old_rels))+1)
    max_id=max(int(x.get('id')) for x in old_anchors.findall(f'.//{{{D}}}cNvPr'))
    anchors=ET.fromstring(artifact.read('xl/drawings/drawing1.xml'));assert len(anchors)==1
    anchor=anchors[0];assert anchor.tag==f'{{{D}}}oneCellAnchor'
    assert anchor.find(f'{{{D}}}from/{{{D}}}row').text=='33'
    rels={x.get('Id'):x.get('Target') for x in ET.fromstring(artifact.read('xl/drawings/_rels/drawing1.xml.rels'))}
    blip=anchor.find(f'.//{{{A}}}blip');media_target=rels[blip.get(f'{{{R}}}embed')]
    media_source=media_target.lstrip('/') if media_target.startswith('/') else posixpath.normpath(posixpath.join('xl/drawings',media_target))
    image_bytes=artifact.read(media_source)
    assert Path(media_source).suffix.lower() in ('.jpg','.jpeg')
    new_media='xl/media/cady_sd27_product.jpeg';assert new_media not in source.namelist()
    blip.set(f'{{{R}}}embed',rid)
    prop=anchor.find(f'.//{{{D}}}cNvPr');prop.set('id',str(max_id+1));prop.set('name','CA-SD-27 product photo')
    old=old_anchors[-1]
    for key in ('col','colOff','rowOff'):anchor.find(f'{{{D}}}from/{{{D}}}{key}').text=old.find(f'{{{D}}}from/{{{D}}}{key}').text
    for axis in ('cx','cy'):anchor.find(f'{{{D}}}ext').set(axis,old.find(f'{{{D}}}ext').get(axis))
    xfrm=anchor.find(f'.//{{{A}}}xfrm');old_xfrm=old.find(f'.//{{{A}}}xfrm')
    if xfrm is not None and old_xfrm is not None:
        old_off=old_xfrm.find(f'{{{A}}}off');off=xfrm.find(f'{{{A}}}off')
        off.set('x',old_off.get('x'));off.set('y',str(int(old_off.get('y'))+99*12700))
        for axis in ('cx','cy'):xfrm.find(f'{{{A}}}ext').set(axis,old_xfrm.find(f'{{{A}}}ext').get(axis))
    new_draw=old_draw.replace('</xdr:wsDr>',ET.tostring(anchor,encoding='unicode')+'</xdr:wsDr>',1)
    new_rel=f'<Relationship Id="{rid}" Type="{R}/image" Target="../media/cady_sd27_product.jpeg"/>'
    new_rels=old_rels.replace('</Relationships>',new_rel+'</Relationships>',1)
    assert re.search(r'<Default\b[^>]*Extension="jpeg"[^>]*ContentType="image/jpeg"',source.read('[Content_Types].xml').decode())
    updates={'xl/worksheets/sheet1.xml':new_sheet.encode(),'xl/drawings/drawing1.xml':new_draw.encode(),'xl/drawings/_rels/drawing1.xml.rels':new_rels.encode()}
    with ZipFile(TARGET,'w') as output:
        for info in source.infolist():output.writestr(info,updates.get(info.filename,source.read(info.filename)))
        output.writestr(new_media,image_bytes)

with ZipFile(SOURCE) as before,ZipFile(TARGET) as after:
    changed=[name for name in before.namelist() if before.read(name)!=after.read(name)]
    assert set(changed)==set(updates)
    assert all(before.read(name)==after.read(name) for name in before.namelist() if name not in updates)
    assert old_values=={k:v for k,v in values(after,'xl/worksheets/sheet1.xml').items() if int(re.search(r'\d+',k).group())<=33}
    assert len(ET.fromstring(after.read('xl/drawings/drawing1.xml')))==33
    assert old_draw.replace('</xdr:wsDr>','') in new_draw
    assert new_sheet.count('<mergeCell ref="A32:A34"/>')==1 and '<mergeCell ref="A32:A33"/>' not in new_sheet
    audit={'source_sha256':EXPECTED,'output_sha256':hashlib.sha256(TARGET.read_bytes()).hexdigest(),'source_bytes':SOURCE.stat().st_size,'output_bytes':TARGET.stat().st_size,'changed_parts':changed,'added_parts':[new_media],'old_92_visible_images_and_all_other_parts_byte_identical':True,'old_business_values_unchanged':True,'new_sku':'CA-SD-27','merchant_merge':'A32:A34','merchant':'桐乡市嘉何纺织有限公司','desktop_source_unchanged':hashlib.sha256(SOURCE.read_bytes()).hexdigest()==EXPECTED}
    (HERE/'master_append_audit.json').write_text(json.dumps(audit,ensure_ascii=False,indent=2))
print(TARGET)
print('Appended CA-SD-27 only; extended existing merchant merge; preserved all old 92 visible images and other native parts.')
