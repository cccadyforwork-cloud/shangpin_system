import json
import re
import shutil
from pathlib import Path
from PIL import Image, ImageOps

ROOT=Path('/Users/cc/Documents/GitHub/shangpin_system')
OUT=Path(__file__).parent
merchant=json.loads((OUT/'merchant_mapping.json').read_text())
evidence={x['sku']:x for x in json.loads((OUT/'non_amazon_image_evidence.json').read_text())}
ledger=json.loads((ROOT/'data/distribution_workbench/ledger.json').read_text())
batch=next(b for b in ledger['batches'] if b['id']=='distribution-cccady-christmas-2026-11-13')
current={r['sku']:r for r in batch['rows']}
thumbs=OUT/'embedded_images'
thumbs.mkdir(exist_ok=True)
records=[]
supplements={
    'CA-SD-18':'/Users/cc/Desktop/截屏2026-11-16 13.10.32.png',
    'CA-SD-19':'/Users/cc/Desktop/截屏2026-11-16 13.10.20.png',
    'CA-SD-06':'/var/folders/8z/ct8z647917nctctpgfh4lhx80000gn/T/TemporaryItems/NSIRD_screencaptureui_KqSXCx/截屏2026-11-16 13.18.37.png',
    'CA-SD-07':'/var/folders/8z/ct8z647917nctctpgfh4lhx80000gn/T/TemporaryItems/NSIRD_screencaptureui_SdPJKj/截屏2026-11-16 13.19.36.png',
    'CA-SD-08':'/Users/cc/Desktop/截屏2026-11-16 13.20.13.png',
    'CA-SD-20':'/Users/cc/Desktop/截屏2026-11-16 13.22.48.png',
    'CA-SD-21':'/Users/cc/Desktop/截屏2026-11-16 13.22.58.png',
    'CA-SD-22':'/Users/cc/Desktop/截屏2026-11-16 13.23.05.png',
}
shop_corrections={
    'CA-SD-05':'义乌市凤织针纺织品有限公司',
    'CA-SD-07':'绍兴南盛纺织品有限公司',
    'CA-SD-15':'义乌市振顺电子商务有限公司',
}
supplement_dir=OUT/'supplements'
supplement_dir.mkdir(exist_ok=True)
for sku,source in list(supplements.items()):
    dest=supplement_dir/(sku+'.png')
    shutil.copy2(source,dest)
    supplements[sku]=str(dest)
for shop,skus in merchant['groups'].items():
    for sku in skus:
        source=next(r for r in merchant['rows'] if r['sku']==sku)
        photo=evidence.get(sku,{}).get('path') or source.get('amazon_original_image_local') or ''
        if sku in supplements:photo=supplements[sku]
        if sku=='CA-SD-24':photo=str(ROOT/current[sku]['image_groups']['default']['generated_files'][0])
        note=source['product_name']
        variant=source.get('variant','')
        if variant and variant not in note and '款式' not in note:
            if re.fullmatch(r'\d{1,2}',variant):note+='\n款式'+variant
            elif re.search(r'[A-Za-z0-9]',variant):note+='\n'+variant
        name=source['product_name']
        if sku=='CA-SD-03':
            name='红边雪花小矮人桌旗'
            note=name+'\n采购款式1'
        record={'sku':sku,'shop':shop_corrections.get(sku,shop),'name':name,'note':note,'image':'','source_image':photo}
        if photo:
            path=Path(photo)
            assert path.is_file(),path
            with Image.open(path) as image:
                thumb=ImageOps.contain(image.convert('RGB'),(640,640))
                path=thumbs/(sku+'.jpg')
                thumb.save(path,quality=93)
                width,height=thumb.size
            record.update(image=str(path),image_width=width,image_height=height)
        records.append(record)
assert len(records)==30 and len({r['sku'] for r in records})==30
assert len({r['shop'] for r in records})==16
assert sum(bool(r['image']) for r in records)==30
(OUT/'sheet_data.json').write_text(json.dumps(records,ensure_ascii=False,indent=2))
link=OUT/'node_modules'
if not link.exists():link.symlink_to('/Users/cc/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules',target_is_directory=True)
print('records',len(records),'shops',16,'pictures',30,'missing',0)
