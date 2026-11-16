"""Graft two artifact-authored rows/photos into the current WPS master package."""
import copy
import hashlib
import html
import json
import posixpath
import re
import xml.etree.ElementTree as ET
from pathlib import Path
from zipfile import ZipFile

HERE=Path(__file__).resolve().parent
config=json.loads((HERE/'master_append_config.json').read_text())
source=Path(config['source'])
assert hashlib.sha256(source.read_bytes()).hexdigest()==config['expected_sha256'], 'Source changed during authoring.'
assert config['shop'] and not re.search(r'\.\.\.|…',config['shop']), 'Unconfirmed shop.'
S='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
R='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
D='http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
A='http://schemas.openxmlformats.org/drawingml/2006/main'
P='http://schemas.openxmlformats.org/package/2006/relationships'
ET.register_namespace('xdr',D)
ET.register_namespace('a',A)
ET.register_namespace('r',R)

def cells(z,sheetname):
    strings=[]
    if 'xl/sharedStrings.xml' in z.namelist():
        strings=[''.join(si.itertext()) for si in ET.fromstring(z.read('xl/sharedStrings.xml'))]
    root=ET.fromstring(z.read(sheetname))
    out={}
    for cell in root.findall(f'.//{{{S}}}sheetData/{{{S}}}row/{{{S}}}c'):
        typ=cell.get('t')
        if typ=='inlineStr':value=''.join(cell.find(f'{{{S}}}is').itertext())
        else:
            v=cell.find(f'{{{S}}}v')
            value=v.text if v is not None else None
            if typ=='s' and value is not None:value=strings[int(value)]
        out[cell.get('r')]=value
    return out

with ZipFile(source) as original,ZipFile(HERE/'master_append_artifact.xlsx') as scratch:
    original_sheet=original.read('xl/worksheets/sheet1.xml').decode()
    root=ET.fromstring(original_sheet)
    assert root.find(f'{{{S}}}dimension').get('ref')=='A1:D31'
    assert root.find(f'{{{S}}}sheetData/{{{S}}}row[@r="32"]') is None
    values=cells(scratch,'xl/worksheets/sheet1.xml')
    original_values=cells(original,'xl/worksheets/sheet1.xml')
    assert not any(v in ('CA-SD-25','CA-SD-26') for v in original_values.values())
    old_row=root.find(f'{{{S}}}sheetData/{{{S}}}row[@r="31"]')
    style_by_col={re.match(r'[A-Z]+',c.get('r')).group():c.get('s') for c in old_row}
    rows=[]
    for i,p in enumerate(config['products']):
        rn=32+i
        expected=[config['shop'] if i==0 else None,None,p['sku'],p['note']]
        assert [values.get(f'{letter}{rn}') for letter in 'ABCD']==expected
        content=[]
        for letter,value in zip('ABCD',expected):
            style=style_by_col[letter]
            if value is None:cell=f'<c r="{letter}{rn}" s="{style}"/>'
            else:cell=f'<c r="{letter}{rn}" s="{style}" t="inlineStr"><is><t xml:space="preserve">{html.escape(value,quote=False)}</t></is></c>'
            content.append(cell)
        rows.append(f'<row r="{rn}" ht="99" customHeight="1" spans="1:4">'+''.join(content)+'</row>')
    modified_sheet=original_sheet.replace('ref="A1:D31"','ref="A1:D33"',1)
    modified_sheet=modified_sheet.replace('</sheetData>',''.join(rows)+'</sheetData>',1)
    match=re.search(r'<mergeCells count="(\d+)">',modified_sheet)
    assert match
    modified_sheet=modified_sheet[:match.start()]+modified_sheet[match.start():].replace(match.group(),f'<mergeCells count="{int(match.group(1))+1}">',1)
    modified_sheet=modified_sheet.replace('</mergeCells>','<mergeCell ref="A32:A33"/></mergeCells>',1)

    old_draw=original.read('xl/drawings/drawing1.xml').decode()
    old_anchors=ET.fromstring(old_draw)
    assert len(old_anchors)==30
    old_rel=original.read('xl/drawings/_rels/drawing1.xml.rels').decode()
    rids=[int(x) for x in re.findall(r'Id="rId(\d+)"',old_rel)]
    max_id=max(int(c.get('id')) for c in old_anchors.findall(f'.//{{{D}}}cNvPr'))
    scratch_rel={x.get('Id'):x.get('Target') for x in ET.fromstring(scratch.read('xl/drawings/_rels/drawing1.xml.rels'))}
    new_anchors=[]
    new_rels=[]
    media={}
    for i,(anchor,product) in enumerate(zip(ET.fromstring(scratch.read('xl/drawings/drawing1.xml')),config['products'])):
        assert anchor.tag==f'{{{D}}}oneCellAnchor'
        assert int(anchor.find(f'{{{D}}}from/{{{D}}}row').text)==31+i
        rid=anchor.find(f'.//{{{A}}}blip').get(f'{{{R}}}embed')
        media_target=scratch_rel[rid]
        source_media=media_target.lstrip('/') if media_target.startswith('/') else posixpath.normpath(posixpath.join('xl/drawings',media_target))
        suffix=Path(source_media).suffix.lower()
        assert suffix in ('.png','.jpg','.jpeg','.webp')
        # The WPS source declares uppercase JPG separately. Reuse its valid
        # jpeg declaration without adding a case-insensitive duplicate Default.
        if suffix=='.jpg':suffix='.jpeg'
        file_name=f'cady_sd{25+i}_order_photo{suffix}'
        media_name='xl/media/'+file_name
        assert media_name not in original.namelist()
        media[media_name]=scratch.read(source_media)
        new_rid='rId'+str(max(rids)+i+1)
        anchor.find(f'.//{{{A}}}blip').set(f'{{{R}}}embed',new_rid)
        # Match the existing WPS image anchors exactly for horizontal centering.
        old=old_anchors[-1]
        frm=anchor.find(f'{{{D}}}from')
        for key in ('col','colOff','rowOff'):frm.find(f'{{{D}}}{key}').text=old.find(f'{{{D}}}from/{{{D}}}{key}').text
        for axis in ('cx','cy'):anchor.find(f'{{{D}}}ext').set(axis,old.find(f'{{{D}}}ext').get(axis))
        props=anchor.find(f'.//{{{D}}}cNvPr')
        props.set('id',str(max_id+i+1));props.set('name',product['sku']+' order photo')
        # Keep the imported native xfrm offset consistent when present.
        xfrm=anchor.find(f'.//{{{A}}}xfrm')
        old_xfrm=old.find(f'.//{{{A}}}xfrm')
        if xfrm is not None and old_xfrm is not None:
            old_off=old_xfrm.find(f'{{{A}}}off')
            xfrm.find(f'{{{A}}}off').set('x',old_off.get('x'))
            xfrm.find(f'{{{A}}}off').set('y',str(int(old_off.get('y'))+(i+1)*99*12700))
            for axis in ('cx','cy'):xfrm.find(f'{{{A}}}ext').set(axis,old_xfrm.find(f'{{{A}}}ext').get(axis))
        new_anchors.append(ET.tostring(anchor,encoding='unicode'))
        new_rels.append(f'<Relationship Id="{new_rid}" Type="{R}/image" Target="../media/{file_name}"/>')
    assert len(new_anchors)==2
    modified_draw=old_draw.replace('</xdr:wsDr>',''.join(new_anchors)+'</xdr:wsDr>',1)
    modified_rel=old_rel.replace('</Relationships>',''.join(new_rels)+'</Relationships>',1)
    updates={'xl/worksheets/sheet1.xml':modified_sheet.encode(),'xl/drawings/drawing1.xml':modified_draw.encode(),'xl/drawings/_rels/drawing1.xml.rels':modified_rel.encode()}
    types=original.read('[Content_Types].xml').decode()
    original_types=types
    mime_by_ext={'png':'image/png','jpg':'image/jpeg','jpeg':'image/jpeg','webp':'image/webp'}
    for ext in sorted({Path(name).suffix.lstrip('.') for name in media}):
        if not re.search(r'<Default\b[^>]*Extension="'+re.escape(ext)+r'"',types):
            types=types.replace('</Types>',f'<Default Extension="{ext}" ContentType="{mime_by_ext[ext]}"/></Types>',1)
    if types!=original_types:updates['[Content_Types].xml']=types.encode()
    target=HERE/'圣诞总表.xlsx'
    with ZipFile(target,'w') as output:
        for info in original.infolist():output.writestr(info,updates.get(info.filename,original.read(info.filename)))
        for name,content in media.items():output.writestr(name,content)

with ZipFile(source) as before,ZipFile(target) as after:
    changed=[n for n in before.namelist() if before.read(n)!=after.read(n)]
    assert set(changed)<=set(updates)
    assert all(before.read(n)==after.read(n) for n in before.namelist() if n not in updates)
    for num in (2,3):
        assert before.read(f'xl/worksheets/sheet{num}.xml')==after.read(f'xl/worksheets/sheet{num}.xml')
        assert before.read(f'xl/drawings/drawing{num}.xml')==after.read(f'xl/drawings/drawing{num}.xml')
    assert cells(before,'xl/worksheets/sheet1.xml')=={k:v for k,v in cells(after,'xl/worksheets/sheet1.xml').items() if int(re.search(r'\d+',k).group())<=31}
    assert len(ET.fromstring(after.read('xl/drawings/drawing1.xml')))==32
    assert old_draw.replace('</xdr:wsDr>','') in modified_draw
    audit={'source_sha256':config['expected_sha256'],'output_sha256':hashlib.sha256(target.read_bytes()).hexdigest(),'source_bytes':source.stat().st_size,'output_bytes':target.stat().st_size,'changed_parts':changed,'added_parts':list(media),'old_90_images_and_other_parts_byte_identical':True,'new_skus':[p['sku'] for p in config['products']],'new_shop_merge':'A32:A33','shop':config['shop'],'supplier_url':config.get('supplier_url'),'desktop_source_unchanged':hashlib.sha256(source.read_bytes()).hexdigest()==config['expected_sha256']}
    (HERE/'master_append_audit.json').write_text(json.dumps(audit,ensure_ascii=False,indent=2))
print(target)
print('Preserved original 90 images, sheet2/3 and all pre-existing cell values/styles; appended two artifact-authored rows/photos.')
