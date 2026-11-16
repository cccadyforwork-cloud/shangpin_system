"""Preserve Amazon's package while transferring artifact-authored cell values."""
import html,json,re
from pathlib import Path
from zipfile import ZipFile
from openpyxl import load_workbook

directory=Path(__file__).parent
manifest=json.loads((directory/'artifact_changes.json').read_text())
source=Path(manifest['source'])
output=directory/'二店_圣诞桌布09-11及25-26单链接V6.xlsm'
authored=load_workbook(manifest['intermediate'],read_only=True,data_only=True)['Template']
authored_rows={i:tuple(r) for i,r in enumerate(authored.iter_rows(min_row=7,max_row=11,values_only=True),7)}
def colnum(ref):
    n=0
    for c in re.match('[A-Z]+',ref).group():n=n*26+ord(c)-64
    return n

def xmlcell(ref,value,attrs=''):
    attrs=re.sub(r'\s(?:r|t)="[^"]*"','',attrs)
    if isinstance(value,(int,float)):
        return f'<c r="{ref}"{attrs} t="n"><v>{value}</v></c>'
    return f'<c r="{ref}"{attrs} t="inlineStr"><is><t>{html.escape(str(value),quote=False)}</t></is></c>'

changes=manifest['changes']
for c in changes:
    ref,value=c['ref'],c['value']
    rn=int(re.search(r'\d+',ref).group())
    assert authored_rows[rn][colnum(ref)-1]==value,(ref,authored_rows[rn][colnum(ref)-1],value)

with ZipFile(source) as old:
    xml=old.read('xl/worksheets/sheet5.xml').decode()
    original=xml
    for rn in (7,8,9):
        change=next(c for c in changes if c['ref']==f'C{rn}')
        pattern=rf'<c\b([^>]*\br="C{rn}"[^>]*)>.*?</c>'
        match=re.search(pattern,xml,re.S)
        assert match,f'Missing C{rn}'
        xml=xml[:match.start()]+xmlcell(f'C{rn}',change['value'],match[1])+xml[match.end():]
    styles={}
    row9=re.search(r'<row\b[^>]*\br="9"[^>]*>(.*?)</row>',original,re.S).group(1)
    for cell in re.finditer(r'<c\b([^>]*\br="([A-Z]+)9"[^>]*)>',row9):
        sm=re.search(r'\bs="([^"]+)"',cell[1])
        if sm:styles[cell[2]]=f' s="{sm[1]}"'
    for rn in (10,11):
        assert not re.search(rf'<row\b[^>]*\br="{rn}"',xml)
        cells=[]
        for c in sorted((c for c in changes if re.search(r'\d+',c['ref']).group()==str(rn)),key=lambda c:colnum(c['ref'])):
            letters=re.match('[A-Z]+',c['ref']).group()
            cells.append(xmlcell(c['ref'],c['value'],styles.get(letters,'')))
        xml=xml.replace('</sheetData>',f'<row r="{rn}" spans="1:291">'+''.join(cells)+'</row></sheetData>',1)
    xml,count=re.subn(r'<dimension ref="([^"]+)"\s*/>', '<dimension ref="A1:KE11"/>',xml,count=1)
    assert count==1
    with ZipFile(output,'w') as new:
        for info in old.infolist():new.writestr(info,xml.encode() if info.filename=='xl/worksheets/sheet5.xml' else old.read(info.filename))
print(output)
