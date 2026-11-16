"""Publish inspected replacement mains, corrected size images and original auxiliaries."""
import json
import shutil
import sys
import zipfile
from datetime import datetime
from pathlib import Path

from PIL import Image

ROOT=Path('/Users/cc/Documents/GitHub/shangpin_system')
sys.path.insert(0,str(ROOT))
from app.refurb_image_workflow import prepare_amazon_upload_image, _store
from app.batch_fast_workbench import load_ledger, save_ledger

WORK=Path(__file__).parent
LEDGER=ROOT/'data/distribution_workbench/ledger.json'
BATCH='distribution-cccady-christmas-2026-11-13'
DESKTOP=Path('/Users/cc/Desktop/二店圣诞商品图_13款')
EXCLUDE={'CA-SD-12':{7},'CA-SD-13':{6},'CA-SD-14':{7,8},'CA-SD-16':{6,7}}
CORRECTED={'CA-SD-05':{2},'CA-SD-12':{2},'CA-SD-24':set(range(2,9))}
DIMENSIONS={
    'CA-SD-01':'180×35cm','CA-SD-02':'180×35cm','CA-SD-03':'180×35cm','CA-SD-04':'180×35cm',
    'CA-SD-05':'183×33cm','CA-SD-12':'137×45cm','CA-SD-13':'140×45cm','CA-SD-14':'140×45cm',
    'CA-SD-15':'约140×45cm（55×18in）','CA-SD-16':'140×45cm','CA-SD-17':'140×45cm',
    'CA-SD-23':'45×45cm／4件装','CA-SD-24':'120×80cm',
}
manifest=json.loads((WORK/'reference_manifest.json').read_text())
assert len(manifest)==13 and all(x.get('files') for x in manifest)
plan=[]
for item in manifest:
    sku=item['sku']
    target=(ROOT/item['files'][0]).parent.parent/'generated_images'
    for index,reference in enumerate(item['files'],1):
        if index in EXCLUDE.get(sku,set()):continue
        edited=index==1 or index in CORRECTED.get(sku,set())
        source=target/f'{sku}-{index:02d}.png' if edited else ROOT/reference
        assert source.is_file(),f'Missing reviewed image {source}'
        with Image.open(source) as image:
            assert max(image.size)>=500,(source,image.size)
            if index==1:
                assert image.width==image.height and image.width>=1000,(source,image.size)
        plan.append((item,index,source,edited,target))

results=[]
staging=WORK/'upload_staging'
staging.mkdir(exist_ok=True)
for item in manifest:
    sku=item['sku']
    entries=[]
    output=[]
    review_label='待核对_' if sku=='CA-SD-03' else ''
    folder=DESKTOP/f'{sku}_{review_label}{item["name"]}'
    folder.mkdir(parents=True,exist_ok=True)
    for _,index,source,edited,target in (x for x in plan if x[0]['sku']==sku):
        target.mkdir(parents=True,exist_ok=True)
        destination=target/f'{sku}-{index:02d}.jpg'
        if edited:
            temporary=staging/f'{sku}-{index:02d}.png'
            shutil.copy2(source,temporary)
            prepare_amazon_upload_image(temporary,destination)
        else:
            with Image.open(source) as image:assert image.format=='JPEG'
            shutil.copy2(source,destination)
        with Image.open(destination) as image:
            image.verify()
        assert destination.stat().st_size<=4_500_000
        output.append(_store(destination))
        final_number=len(output)
        desktop_name='01_主图.jpg' if index==1 else f'{final_number:02d}_辅图.jpg'
        shutil.copy2(destination,folder/desktop_name)
        entries.append({'source_index':index,'file':_store(destination),'desktop_name':desktop_name,
            'operation':'新场景主图' if index==1 else ('实采尺寸修正' if edited else '原辅图提取')})
    archive=target.parent/f'{sku}_{item["name"]}_新图组.zip'
    with zipfile.ZipFile(archive,'w',compression=zipfile.ZIP_DEFLATED) as z:
        for entry in entries:z.write(ROOT/entry['file'],entry['desktop_name'])
    results.append({'id':item['id'],'sku':sku,'name':item['name'],'files':output,'zip':_store(archive),
        'desktop_folder':str(folder),'dimensions':DIMENSIONS[sku],'entries':entries,
        'excluded_reference_indices':sorted(EXCLUDE.get(sku,set()))})

data=load_ledger(LEDGER)
batch=next(b for b in data['batches'] if b['id']==BATCH)
for result in results:
    row=next(r for r in batch['rows'] if r['id']==result['id'])
    group=row.setdefault('image_groups',{}).setdefault('default',{})
    group.update(generated_files=result['files'],zip=result['zip'],status='已生成',error='',
        generated_at=datetime.now().astimezone().isoformat(timespec='seconds'),
        generation_mode='main_replacement_original_auxiliaries',confirmed_dimensions=result['dimensions'],
        image_operations=result['entries'],excluded_reference_indices=result['excluded_reference_indices'],
        exclusion_reason='单片窗幔，排除展示两片的场景图' if result['excluded_reference_indices'] else '',
        desktop_folder=result['desktop_folder'])
    if result['sku']=='CA-SD-03':
        group.update(label='款式待核对',review_required=True,
            review_note='原链接现图为米色红边小矮人驯鹿桌旗，与台账鹿角小矮人绿植描述不同；图组按原链接现图制作。')
    row['status']='已上传'
save_ledger(data,LEDGER)
(WORK/'delivery_manifest.json').write_text(json.dumps(results,ensure_ascii=False,indent=2))
print(json.dumps({'products':len(results),'images':sum(len(x['files']) for x in results),'desktop':str(DESKTOP)},ensure_ascii=False))
