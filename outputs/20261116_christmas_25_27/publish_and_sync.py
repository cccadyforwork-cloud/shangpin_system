"""Publish the explicitly requested standalone 25–27 scope and append SKU 27."""
import copy
import hashlib
import json
import os
import shutil
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo
from zipfile import ZipFile

ROOT=Path('/Users/cc/Documents/GitHub/shangpin_system')
OUT=Path(__file__).parent
LEDGER=ROOT/'data/distribution_workbench/ledger.json'
BATCH='distribution-cccady-christmas-2026-11-13'
APP=Path('/Users/cc/Library/Application Support/shangpin_system/distribution_workbench')/BATCH
NAME='二店_圣诞长方形桌布25-27单链接V1.xlsm'
MASTER=Path('/Users/cc/Desktop/圣诞总表.xlsx')
FOLDER=Path('/Users/cc/Desktop/二店圣诞铺货_只上传这三份')
OLD_DESKTOP=FOLDER/'二店_圣诞桌布09-11及25-26_上传.xlsm'
NEW_DESKTOP=FOLDER/'二店_圣诞长方形桌布25-27_上传.xlsm'
COMBINED_NAME='二店_圣诞桌布09-11及25-26单链接V6.xlsm'

def digest(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()

def checked_copy(source,target):
    target.parent.mkdir(parents=True,exist_ok=True)
    temporary=target.with_name(target.name+'.pending')
    shutil.copy2(source,temporary)
    assert digest(temporary)==digest(source)
    with ZipFile(temporary) as z:
        assert z.testzip() is None
    os.replace(temporary,target)

def retire_combined(row,stamp):
    active=[]
    retired=[]
    for version in row.get('output_versions',[]):
        (retired if Path(version['path']).name==COMBINED_NAME else active).append(version)
    row['output_versions']=active
    if retired:
        row.setdefault('archived_output_versions',[]).extend([
            {**v,'archived_at':stamp,'reason':'用户改为25–27独立原始模板上传，不再与09–11合并'}
            for v in retired])

def main():
    template_audit=json.loads((OUT/'validation_and_pricing.json').read_text())
    master_audit=json.loads((OUT/'master_append_audit.json').read_text())
    metadata=json.loads((OUT/'evidence/metadata.json').read_text())
    assert digest(OUT/NAME)==template_audit['sha256']
    assert template_audit['skus']==['CA-SD-25','CA-SD-26','CA-SD-27']
    assert not template_audit['validation_findings']
    assert digest(MASTER)==master_audit['source_sha256'], 'Desktop master changed during preparation.'
    assert digest(OUT/'圣诞总表.xlsx')==master_audit['output_sha256']
    original=LEDGER.read_bytes()
    data=json.loads(original)
    before=copy.deepcopy(data)
    batch=next(b for b in data['batches'] if b['id']==BATCH)
    assert len(batch['rows'])==32
    assert not any(r.get('sku')=='CA-SD-27' for r in batch['rows'])
    stamp=datetime.now(ZoneInfo('Asia/Shanghai')).isoformat(timespec='seconds')
    archive=Path('/Users/cc/Documents/上品表格归档')/('2026-11-16_桌布25至27独立上传_'+stamp[11:19].replace(':',''))
    archive.mkdir(parents=True,exist_ok=True)
    (archive/'distribution-ledger.before.json').write_bytes(original)
    shutil.copy2(MASTER,archive/MASTER.name)
    if OLD_DESKTOP.exists():
        shutil.copy2(OLD_DESKTOP,archive/OLD_DESKTOP.name)
    if NEW_DESKTOP.exists():
        shutil.copy2(NEW_DESKTOP,archive/NEW_DESKTOP.name)
    app_output=APP/'outputs/grouped'/NAME
    checked_copy(OUT/NAME,app_output)
    new27=copy.deepcopy(next(r for r in batch['rows'] if r.get('sku')=='CA-SD-26'))
    for row in batch['rows']:
        sku=row.get('sku')
        if sku in {'CA-SD-09','CA-SD-10','CA-SD-11','CA-SD-25','CA-SD-26'}:
            retire_combined(row,stamp)
            if sku in {'CA-SD-09','CA-SD-10','CA-SD-11'}:
                assert row['output_versions']
                row['output_file']=max(row['output_versions'],key=lambda v:int(v['version']))['path']
                assert Path(row['output_file']).is_file()
                row['template_group']='圆桌布'
            else:
                row['output_file']=str(app_output)
                row['output_versions']=[{'version':1,'path':str(app_output),'added_at':stamp}]
                row['output_scope']='长方形桌布25-27独立首版'
                row['template_group']='长方形桌布'
    new_id='CC-XMAS-1688-988971318135-5955675216932'
    evidence=ROOT/'data/distribution_workbench/files'/BATCH/new_id/'evidence'
    evidence.mkdir(parents=True,exist_ok=True)
    photo=evidence/'CA-SD-27_product.jpg'
    shot=evidence/'order_screenshot.png'
    shutil.copy2(OUT/'evidence/CA-SD-27_product.jpg',photo)
    shutil.copy2(OUT/'evidence/CA-SD-27_order_screenshot.png',shot)
    new27.update({
        'id':new_id,'sku':'CA-SD-27','product_name':'红底雪点松针长方形桌布',
        'source_title':metadata['product_title'],'order_number':'','purchase_quantity':5,
        'paid_unit_price_cny':19.57,'paid_unit_price_source':'用户1688订单截图2026-11-16 17:55:23',
        'output_file':str(app_output),'output_versions':[{'version':1,'path':str(app_output),'added_at':stamp}],
        'output_scope':'长方形桌布25-27独立首版','template_group':'长方形桌布',
        'status':'可上传','purchase_status':'已采购','supplier_order_status':'待发货',
        'supplier_match_status':'已匹配','note':'新增采购款','added_at':stamp,
        'evidence_images':[str(shot),str(photo)],'image_groups':{},
    })
    new27.pop('archived_output_versions',None)
    supplier=copy.deepcopy(new27['supplier_links'][0])
    supplier.update({'order_number':'','sku_id':metadata['supplier_sku_id'],
        'spec_id':metadata['spec_id'],'variant':metadata['variant']+'／140×180cm',
        'purchase_quantity':5,'purchase_unit_price_cny':19.57,
        'source_evidence':'用户新增订单截图2026-11-16 17:55及HTML自身skuModel精确匹配'})
    new27['supplier_links']=[supplier]
    new27['product_spec']['color']='Red'
    new27['pricing_basis'].update({'purchase_unit_price_cny':19.57,'list_price_usd':9.78,
        'gross_margin_at_price':(9.78*.8-19.57/7.2-.4-1.77)/9.78})
    batch['rows'].insert(next(i for i,r in enumerate(batch['rows']) if r.get('sku')=='CA-SD-26')+1,new27)
    assert len(batch['rows'])==33 and len({r['id'] for r in batch['rows']})==33
    assert len({r['sku'] for r in batch['rows']})==33
    previous=next(b for b in before['batches'] if b['id']==BATCH)
    by_id={r['id']:r for r in batch['rows']}
    allowed={'output_file','output_versions','template_group','archived_output_versions','output_scope'}
    affected={'CA-SD-09','CA-SD-10','CA-SD-11','CA-SD-25','CA-SD-26'}
    for old in previous['rows']:
        actual=by_id[old['id']]
        keys=set(actual)|set(old)
        if old.get('sku') in affected:
            keys-=allowed
        assert all(actual.get(k)==old.get(k) for k in keys), old['id']
    assert {k:v for k,v in batch.items() if k!='rows'}=={k:v for k,v in previous.items() if k!='rows'}
    assert [b for b in data['batches'] if b['id']!=BATCH]==[b for b in before['batches'] if b['id']!=BATCH]
    assert LEDGER.read_bytes()==original, 'Ledger changed concurrently.'
    assert digest(MASTER)==master_audit['source_sha256'], 'Master changed concurrently.'
    data['updated_at']=stamp
    temp=LEDGER.with_suffix('.json.25-27.tmp')
    temp.write_text(json.dumps(data,ensure_ascii=False,indent=2))
    checked_copy(OUT/'圣诞总表.xlsx',MASTER)
    checked_copy(OUT/NAME,NEW_DESKTOP)
    os.replace(temp,LEDGER)
    assert json.loads(LEDGER.read_text())==data
    if OLD_DESKTOP.exists():
        assert digest(OLD_DESKTOP)==digest(archive/OLD_DESKTOP.name)
        OLD_DESKTOP.unlink()
    result={'batch_rows':33,'new_sku':'CA-SD-27','standalone_skus':template_audit['skus'],
        'upload':str(NEW_DESKTOP),'master':str(MASTER),'app_output':str(app_output),
        'archive':str(archive),'old_round_current_restored_to_V5':True,
        'combined_V6_retained_in_archived_history':True}
    (OUT/'delivery_audit.json').write_text(json.dumps(result,ensure_ascii=False,indent=2))
    print(json.dumps(result,ensure_ascii=False))

if __name__=='__main__':
    main()
