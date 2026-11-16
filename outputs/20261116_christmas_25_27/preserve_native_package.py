"""Transfer artifact-authored values into the original Amazon XML package only."""
import html
import json
import re
from pathlib import Path
from zipfile import ZipFile
from openpyxl import load_workbook

directory=Path(__file__).parent
manifest=json.loads((directory/'artifact_changes.json').read_text())
source=Path(manifest['source'])
output=directory/'二店_圣诞长方形桌布25-27单链接V1.xlsm'
authored=load_workbook(manifest['intermediate'],read_only=True,data_only=True)['Template']
authored_rows={index:tuple(row) for index,row in enumerate(authored.iter_rows(min_row=7,max_row=9,values_only=True),7)}

def colnum(ref):
    number=0
    for letter in re.match('[A-Z]+',ref).group():number=number*26+ord(letter)-64
    return number

def xmlcell(ref,value):
    if isinstance(value,(int,float)):
        return f'<c r="{ref}" t="n"><v>{value}</v></c>'
    return f'<c r="{ref}" t="inlineStr"><is><t>{html.escape(str(value),quote=False)}</t></is></c>'

changes=manifest['changes']
for change in changes:
    ref,value=change['ref'],change['value']
    row=int(re.search(r'\d+',ref).group())
    assert authored_rows[row][colnum(ref)-1]==value,(ref,value)

with ZipFile(source) as original:
    xml=original.read('xl/worksheets/sheet5.xml').decode()
    assert not re.search(r'<row\b[^>]*\br="(?:7|8|9)"',xml)
    for row in (7,8,9):
        cells=[xmlcell(c['ref'],c['value']) for c in sorted((c for c in changes if int(re.search(r'\d+',c['ref']).group())==row),key=lambda c:colnum(c['ref']))]
        xml=xml.replace('</sheetData>',f'<row r="{row}" spans="1:291">'+''.join(cells)+'</row></sheetData>',1)
    xml,count=re.subn(r'<dimension ref="[^"]+"\s*/>','<dimension ref="A1:KE9"/>',xml,count=1)
    assert count==1
    with ZipFile(output,'w') as final:
        for info in original.infolist():
            final.writestr(info,xml.encode() if info.filename=='xl/worksheets/sheet5.xml' else original.read(info.filename))
print(output)
