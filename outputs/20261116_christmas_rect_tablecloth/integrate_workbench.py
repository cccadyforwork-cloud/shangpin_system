"""Append the two confirmed purchases without rebuilding the existing batch."""
import copy
import hashlib
import json
import os
import shutil
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

ROOT=Path('/Users/cc/Documents/GitHub/shangpin_system')
OUT=Path(__file__).parent
BATCH='distribution-cccady-christmas-2026-11-13'
LEDGER=ROOT/'data/distribution_workbench/ledger.json'
APP=Path('/Users/cc/Library/Application Support/shangpin_system/distribution_workbench')/BATCH
NAME='二店_圣诞桌布09-11及25-26单链接V6.xlsm'
UPLOAD=OUT/NAME
SOURCE=APP/'templates/TABLECLOTH.xlsm'
ORDER='3317023993009002859'

def sha(blob):
    return hashlib.sha256(blob).hexdigest()

def main():
    assert UPLOAD.is_file() and SOURCE.is_file()
    info=json.loads((OUT/'supplier_info.json').read_text())
    assert info.get('shop'), 'Supplier name or explicit pending label required.'
    original=LEDGER.read_bytes()
    data=json.loads(original)
    before=copy.deepcopy(data)
    batch=next(b for b in data['batches'] if b['id']==BATCH)
    assert len(batch['rows'])==30, 'Unexpected concurrent batch change; inspect before appending.'
    assert not any(r.get('sku') in {'CA-SD-25','CA-SD-26'} for r in batch['rows'])
    stamp=datetime.now(ZoneInfo('Asia/Shanghai')).isoformat(timespec='seconds')
    archive=Path('/Users/cc/Documents/上品表格归档')/('2026-11-16_新增桌布25-26_'+stamp[11:19].replace(':',''))
    archive.mkdir(parents=True,exist_ok=True)
    (archive/'distribution-ledger.before.json').write_bytes(original)
    target=APP/'outputs/grouped'/NAME
    target.parent.mkdir(parents=True,exist_ok=True)
    shutil.copy2(UPLOAD,target)
    old_skus={'CA-SD-09','CA-SD-10','CA-SD-11'}
    for row in batch['rows']:
        if row.get('sku') in old_skus:
            row['output_file']=str(target)
            row['template_group']='桌布'
            row.setdefault('output_versions',[]).append({'version':6,'path':str(target),'added_at':stamp})
    records=[]
    specs=[('25','圣诞松枝星点长方形桌布','防水款-圣诞松枝星点','Red','5955675216930'),
           ('26','红果碎花长方形桌布','防水款-红果碎花','Ivory','5955675216933')]
    source_screenshot=OUT/'evidence/order_screenshot.png'
    for number,name,variant,color,sku_id in specs:
        sku='CA-SD-'+number
        row_id=f'CC-XMAS-1688-{ORDER}-{number}'
        evidence=ROOT/'data/distribution_workbench/files'/BATCH/row_id/'evidence'
        evidence.mkdir(parents=True,exist_ok=True)
        photo=evidence/(sku+'_order_photo.png')
        shutil.copy2(OUT/'evidence'/(sku+'_order_photo.png'),photo)
        clear_photo=OUT/'evidence'/(sku+'_product.jpg')
        product_photo=evidence/(sku+'_product.jpg')
        if clear_photo.is_file():
            shutil.copy2(clear_photo,product_photo)
        order_photo=evidence/'order_screenshot.png'
        shutil.copy2(source_screenshot,order_photo)
        url=info.get('url','')
        supplier={'url':url,'offer_id':info.get('offer_id',''),'sku_id':sku_id,'order_number':ORDER,
                  'variant':variant+'／140×180cm','supplier_name':info['shop'],
                  'purchase_quantity':15,'purchase_unit_price_cny':19.54,
                  'source_evidence':'用户订单截图2026-11-16 15:18及用户提供商品HTML，确认新增SKU25/26'}
        records.append({
            'id':row_id,'product_name':name,'source_title':'圣诞节防水桌布氛围感装饰餐桌布',
            'asin':'','row_number':None,'source_type':'1688_order','link':'',
            'supplier_links':[supplier],'competitor_links':[],'competitor_html':'',
            'source_template':str(SOURCE),'output_file':str(target),
            'output_versions':[{'version':6,'path':str(target),'added_at':stamp}],
            'status':'可上传','purchase_status':'已采购','note':'补入采购款',
            'store_id':'2店','source_group':'长方形桌布','order_number':ORDER,
            'sku':sku,'template_group':'桌布','listing_route':'Haul Generic',
            'sku_review_status':'已确认','template_status':'已填表',
            'supplier_match_status':'已匹配' if url else '待补1688链接',
            'supplier_name':info['shop'],'supplier_name_confirmed':info.get('confirmed',False),
            'supplier_login_id':info.get('seller_login_id',''),
            'supplier_source_html':'/Users/cc/Desktop/圣诞节防水桌布氛围感装饰餐桌布餐桌ins风拍照背景布摆摊耐脏布 - 阿里巴巴.html',
            'purchase_quantity':15,'paid_unit_price_cny':19.54,
            'paid_unit_price_source':'1688已购订单截图2026-11-16 15:18',
            'pricing_basis':{'purchase_unit_price_cny':19.54,'fx_rate_cny_per_usd':7.2,
                'first_leg_cost_usd':0.4,'shipping_fee_usd':1.77,'commission_rate':0.15,
                'return_rate':0.05,'target_gross_margin':0.3,'list_price_usd':9.77,
                'gross_margin_at_price':(9.77*(1-0.15-0.05)-19.54/7.2-0.4-1.77)/9.77},
            'product_spec':{'length_cm':180,'width_cm':140,'shape':'Rectangular',
                'color':color,'material':'Polyester','sale_unit_quantity':1},
            'packaging_basis':{'source':'用户本批授权暂按1.77美元配送档，非实测',
                'length_cm':15,'width_cm':10,'height_cm':4,'weight_g':200},
            'supplier_reported_packaging':{'source':'1688商品HTML对应140×180cm选款，非本体净重',
                'length_cm':24,'width_cm':19,'height_cm':2.5,'weight_g':260},
            'evidence_images':[str(order_photo),str(product_photo if product_photo.is_file() else photo)],
            'image_groups':{},
            'added_at':stamp,
        })
    position=next(i for i,r in enumerate(batch['rows']) if r.get('sku')=='CA-SD-11')+1
    batch['rows'][position:position]=records
    previous=next(b for b in before['batches'] if b['id']==BATCH)
    after_rows={r['id']:r for r in batch['rows']}
    for row in previous['rows']:
        actual=copy.deepcopy(after_rows[row['id']])
        if row.get('sku') in old_skus:
            for field in ('output_file','output_versions','template_group'):
                actual[field]=copy.deepcopy(row[field])
        assert actual==row, row['id']
    for old in before['batches']:
        if old['id']!=BATCH:
            assert next(b for b in data['batches'] if b['id']==old['id'])==old
    assert len(batch['rows'])==32
    assert len({r['id'] for r in batch['rows']})==32
    assert len({r['sku'] for r in batch['rows']})==32
    assert LEDGER.read_bytes()==original, 'Concurrent ledger change; retry from fresh data.'
    data['updated_at']=stamp
    temporary=LEDGER.with_suffix('.json.rect-tablecloth.tmp')
    temporary.write_text(json.dumps(data,ensure_ascii=False,indent=2),encoding='utf-8')
    os.replace(temporary,LEDGER)
    assert json.loads(LEDGER.read_text())==data
    audit={'batch_id':BATCH,'before_rows':30,'after_rows':32,'new_skus':['CA-SD-25','CA-SD-26'],
           'updated_existing_skus':sorted(old_skus),'unchanged_existing_rows':27,
           'output':str(target),'backup':str(archive),'original_sha256':sha(original),
           'new_sha256':sha(LEDGER.read_bytes()),'supplier_info':info}
    (OUT/'integration_audit.json').write_text(json.dumps(audit,ensure_ascii=False,indent=2))
    print(json.dumps(audit,ensure_ascii=False))

if __name__=='__main__':
    main()
