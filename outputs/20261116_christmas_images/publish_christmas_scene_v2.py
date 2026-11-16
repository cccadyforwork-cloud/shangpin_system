"""Replace reviewed scenes while retaining one current desktop image set."""
import json
import shutil
import sys
import zipfile
from datetime import datetime
from pathlib import Path

from PIL import Image, ImageOps, ImageDraw

ROOT=Path('/Users/cc/Documents/GitHub/shangpin_system')
sys.path.insert(0,str(ROOT))
from app.batch_fast_workbench import load_ledger,save_ledger
from app.refurb_image_workflow import prepare_amazon_upload_image,_store

WORK=Path(__file__).parent
LEDGER=ROOT/'data/distribution_workbench/ledger.json'
BATCH='distribution-cccady-christmas-2026-11-13'
DESKTOP=Path('/Users/cc/Desktop/二店圣诞商品图_13款')
manifest=json.loads((WORK/'delivery_manifest.json').read_text())
EXTRAS={'CA-SD-01':{4,6},'CA-SD-02':{5,7},'CA-SD-03':{5,6},'CA-SD-04':{4,6},'CA-SD-05':{7},'CA-SD-23':{4,8}}
plan=[]
for item in manifest:
    folder=(ROOT/item['files'][0]).parent.parent/'christmas_scene_v2'
    for entry in item['entries']:
        index=entry['source_index']
        if index!=1 and index not in EXTRAS.get(item['sku'],set()):continue
        source=folder/f'{item["sku"]}-{index:02d}.png'
        assert source.is_file(),source
        with Image.open(source) as image:
            assert image.width==image.height and image.width>=1000,(source,image.size)
        plan.append((item,entry,source))
assert len(plan)==24,len(plan)

archive=Path('/Users/cc/Documents/上品表格归档/2026-11-16_圣诞图片_场景调整前')
if not archive.exists():shutil.copytree(DESKTOP,archive)
previous=WORK/'delivery_manifest_before_christmas_scene_v2.json'
if not previous.exists():shutil.copy2(WORK/'delivery_manifest.json',previous)
staging=WORK/'upload_staging_scene_v2'
staging.mkdir(exist_ok=True)
for item,entry,source in plan:
    temporary=staging/source.name
    shutil.copy2(source,temporary)
    destination=ROOT/entry['file']
    prepare_amazon_upload_image(temporary,destination)
    shutil.copy2(destination,Path(item['desktop_folder'])/entry['desktop_name'])
    entry['previous_operation']=entry['operation']
    entry['operation']='圣诞场景主图' if entry['source_index']==1 else '圣诞场景辅图'
    entry['scene_revision']=2
    entry['scene_source']=_store(source)

for item in manifest:
    with zipfile.ZipFile(ROOT/item['zip'],'w',compression=zipfile.ZIP_DEFLATED) as z:
        for e in item['entries']:z.write(ROOT/e['file'],e['desktop_name'])

data=load_ledger(LEDGER)
batch=next(b for b in data['batches'] if b['id']==BATCH)
for item in manifest:
    row=next(r for r in batch['rows'] if r['id']==item['id'])
    group=row['image_groups']['default']
    group.update(image_operations=item['entries'],scene_theme='Christmas',scene_revision=2,
        scene_rule='主图和场景辅图均使用明确圣诞布景；尺寸图与无场景细节图保留信息展示。',
        generated_at=datetime.now().astimezone().isoformat(timespec='seconds'),status='已生成',error='')
save_ledger(data,LEDGER)
(WORK/'delivery_manifest.json').write_text(json.dumps(manifest,ensure_ascii=False,indent=2))

def contact(entries,path,cols=4,size=320):
    canvas=Image.new('RGB',(cols*size,((len(entries)+cols-1)//cols)*(size+25)),'#eeeeee')
    draw=ImageDraw.Draw(canvas)
    for i,(name,file) in enumerate(entries):
        with Image.open(file) as opened:thumb=ImageOps.contain(opened.convert('RGB'),(size,size))
        x=(i%cols)*size;y=(i//cols)*(size+25)
        canvas.paste(thumb,(x,y))
        draw.text((x+5,y+size+3),name,fill='black')
    canvas.save(path,quality=93)

contact([(x['sku'],ROOT/x['files'][0]) for x in manifest],WORK/'main-review-christmas-v2.jpg')
contact([(i['sku']+'-'+str(e['source_index']),ROOT/e['file']) for i,e,_ in plan if e['source_index']!=1],WORK/'scene-aux-review-v2.jpg')
print(json.dumps({'updated_scenes':len(plan),'main':13,'aux':11,'total_images':sum(len(x['files']) for x in manifest),'desktop':str(DESKTOP)},ensure_ascii=False))
