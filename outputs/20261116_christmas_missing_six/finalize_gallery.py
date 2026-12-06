import copy
import hashlib
import json
import os
import re
import shutil
import sys
import zipfile
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo
from PIL import Image, ImageOps, ImageDraw, ImageFont

ROOT=Path('/Users/cc/Documents/GitHub/shangpin_system')
OUT=Path(__file__).parent
LEDGER=ROOT/'data/distribution_workbench/ledger.json'
BATCH='distribution-cccady-christmas-2026-11-13'
TARGETS=['CA-SDZQ-Ball','CA-SDCD-Ball','CA-SDZQ-Snowman','CA-SDCD-Snowman','CA-SDZQ-Santa','CA-SDCD-Santa',
    'CA-SD-06','CA-SD-07','CA-SD-08','CA-SD-09','CA-SD-10','CA-SD-11',
    'CA-SD-18','CA-SD-19','CA-SD-20','CA-SD-21','CA-SD-22','CA-SD-25','CA-SD-26','CA-SD-27']
LABELS=['生活场景','核心卖点','多场景海报','材质细节','白底主图','尺寸规格']
DESKTOP=Path('/Users/cc/Desktop/二店圣诞商品图_新增20款')

def digest(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()

def index_of(entry,position):
    if entry.get('index') is not None:
        return int(entry['index'])
    name=str(entry.get('name') or entry.get('filename') or entry.get('file') or '')
    match=re.match(r'(\d\d)',Path(name).name)
    return int(match.group(1)) if match else position

def read_prompts(folder):
    doc=json.loads((folder/'prompts.json').read_text())
    if isinstance(doc,dict):
        doc=doc.get('jobs',doc.get('prompts',[]))
    return {index_of(e,i):e['prompt'] for i,e in enumerate(doc,1)}

def qa_passed(item,doc):
    values=[item.get(k) for k in ('QA','qa','qa_status','status')]
    values+=[doc.get(k) for k in ('QA','qa_status','qa_complete','completed')]
    accepted=False
    for value in values:
        if isinstance(value,dict) and 'passed' in value:
            if value['passed'] is False:return False
            accepted=accepted or value['passed'] is True
        elif isinstance(value,bool):
            if value is False:return False
            accepted=True
        elif isinstance(value,str):
            status=value.strip().lower()
            if status.startswith(('pending','failed','rejected','in progress','not reviewed')):return False
            if status in ('passed','complete','completed') or status.startswith('passed '):accepted=True
    return accepted

def collect():
    ready=[]
    waiting=[]
    problems=[]
    for sku in TARGETS:
        folder=OUT/sku
        path=folder/'manifest.json'
        if not path.exists():
            waiting.append({'sku':sku,'count':0});continue
        doc=json.loads(path.read_text())
        images=doc.get('images',doc.get('files',[]))
        if len(images)!=6:
            waiting.append({'sku':sku,'count':len(images)});continue
        prompts=read_prompts(folder)
        entries=[]
        pending_review=False
        for position,item in enumerate(images,1):
            index=index_of(item,position)
            raw=item.get('path') or item.get('file') or item.get('filename')
            p=Path(raw)
            if not p.is_absolute():p=folder/p
            if not p.is_file():
                continue
            original=item.get('generated_original') or item.get('generated_source') or item.get('imagegen_original') or ''
            if '/.codex/generated_images/' not in original:
                problems.append(f'{sku}/{index}: no built-in generation provenance')
            with Image.open(p) as image:
                size=image.size
                image.verify()
            if min(size)<1000:
                problems.append(f'{sku}/{index}: resolution {size}')
            if index==3 and size[1]/size[0]<1.35:
                problems.append(f'{sku}/3: poster is not portrait {size}')
            prompt=item.get('prompt') or prompts.get(index)
            if not prompt:
                problems.append(f'{sku}/{index}: missing English prompt')
            qa=item.get('QA',item.get('qa',item.get('qa_status',item.get('status'))))
            if not qa_passed(item,doc):pending_review=True
            entries.append({'index':index,'path':str(p.resolve()),'prompt':prompt,
                'original':original,'pixels':size,'sha256':digest(p),'qa':qa})
        entries.sort(key=lambda e:e['index'])
        if len(entries)!=6:
            waiting.append({'sku':sku,'count':len(entries)})
            continue
        if pending_review:
            waiting.append({'sku':sku,'count':6,'reason':'QA not explicitly passed'})
            continue
        if [e['index'] for e in entries]!=list(range(1,7)):
            problems.append(sku+': missing/duplicate gallery index')
        reference=doc.get('reference') or doc.get('reference_source')
        if isinstance(reference,dict):reference=reference.get('path')
        if not reference or not Path(reference).is_file():problems.append(sku+': reference missing')
        dimensions=doc.get('confirmed_size') or doc.get('dimensions_cm') or doc.get('actual_size_cm') or doc.get('size')
        if not dimensions:problems.append(sku+': confirmed size metadata missing')
        ready.append({'sku':sku,'reference':reference,'dimensions':dimensions,'images':entries})
    hashes=[e['sha256'] for p in ready for e in p['images']]
    if len(hashes)!=len(set(hashes)):problems.append('Duplicate final image content detected')
    return ready,waiting,problems

def contacts(products):
    qadir=OUT/'qa'
    qadir.mkdir(exist_ok=True)
    try:font=ImageFont.truetype('/System/Library/Fonts/Supplemental/Arial.ttf',22)
    except OSError:font=ImageFont.load_default()
    for start in range(0,len(products),4):
        group=products[start:start+4]
        canvas=Image.new('RGB',(1400,410*len(group)),'white')
        draw=ImageDraw.Draw(canvas)
        for row,product in enumerate(group):
            y=row*410
            draw.text((15,y+8),product['sku'],font=font,fill='black')
            for col,source in enumerate([product['reference'],*[e['path'] for e in product['images']]]):
                with Image.open(source) as image:
                    thumb=ImageOps.contain(image.convert('RGB'),(190,350))
                    x=col*200+(200-thumb.width)//2
                    canvas.paste(thumb,(x,y+45+(350-thumb.height)//2))
        canvas.save(qadir/f'contact-{start//4+1}.jpg',quality=93)

def store_path(path):
    try:return str(Path(path).relative_to(ROOT))
    except ValueError:return str(path)

def publish(products):
    assert len(products)==20 and sum(len(x['images']) for x in products)==120
    original=LEDGER.read_bytes()
    data=json.loads(original)
    before=copy.deepcopy(data)
    batch=next(b for b in data['batches'] if b['id']==BATCH)
    rows={r['sku']:r for r in batch['rows']}
    assert set(TARGETS)<=set(rows)
    for sku in TARGETS:
        existing=(rows[sku].get('image_groups') or {}).get('default') or {}
        assert not existing.get('generated_files'), f'{sku} has new concurrent generated images; inspect before replacing.'
    stamp=datetime.now(ZoneInfo('Asia/Shanghai')).isoformat(timespec='seconds')
    archive=Path('/Users/cc/Documents/上品表格归档')/('圣诞缺图六图组_'+stamp.replace(':','').replace('+','_'))
    archive.mkdir(parents=True,exist_ok=True)
    (archive/'distribution-ledger.before.json').write_bytes(original)
    assert not DESKTOP.exists(), 'Desktop destination already exists; preserve and inspect it.'
    staging=DESKTOP.with_name('.'+DESKTOP.name+'.pending')
    assert not staging.exists(), 'Previous staging directory exists; inspect before retry.'
    staging.mkdir()
    result=[]
    combined=[]
    for item in products:
        sku=item['sku'];row=rows[sku]
        target=ROOT/'data/distribution_workbench/files'/BATCH/row['id']/'image_groups/default'
        generated=target/'generated_images'
        references=target/'image_references'
        generated.mkdir(parents=True,exist_ok=True)
        references.mkdir(parents=True,exist_ok=True)
        source=Path(item['reference'])
        ref=references/(sku+'_1688'+source.suffix.lower())
        shutil.copy2(source,ref)
        folder_name=sku+'_'+row['product_name'].replace('/','_')
        local=staging/folder_name;local.mkdir()
        files=[];ops=[];prompt_blocks=[]
        for image in item['images']:
            index=image['index'];name=f'{index:02d}_{LABELS[index-1]}.jpg'
            final=generated/(sku+f'-{index:02d}.jpg')
            assert not final.exists(), 'Existing generated asset would be replaced.'
            with Image.open(image['path']) as picture:
                picture.convert('RGB').save(final,quality=95,subsampling=0)
            with Image.open(final) as picture:picture.verify()
            assert final.stat().st_size<4_500_000
            shutil.copy2(final,local/name)
            files.append(store_path(final))
            ops.append({'source_index':index,'file':store_path(final),'desktop_name':name,
                'operation':'Codex内置生图：'+LABELS[index-1],'generation_source':image['original']})
            prompt_blocks.append(f'{index}. {Path(image["path"]).stem}\n'+image['prompt'].replace('\\n','\n'))
        prompt_text=sku+'\n\n'+'\n\n'.join(prompt_blocks)+'\n'
        (local/'English_Prompts.txt').write_text(prompt_text,encoding='utf-8')
        (target/'English_Prompts.txt').write_text(prompt_text,encoding='utf-8')
        combined.append(prompt_text)
        archive_file=target/(folder_name+'_新图组.zip')
        with zipfile.ZipFile(archive_file,'w',zipfile.ZIP_DEFLATED) as z:
            for op,path in zip(ops,files):z.write(ROOT/path,op['desktop_name'])
            z.writestr('English_Prompts.txt',prompt_text)
        with zipfile.ZipFile(archive_file) as z:
            assert z.testzip() is None and len([n for n in z.namelist() if n.endswith('.jpg')])==6
        if not isinstance(row.get('image_groups'),dict):row['image_groups']={}
        group=row['image_groups'].setdefault('default',{})
        group.update({'label':'六图组','reference_files':[store_path(ref)],'generated_files':files,
            'zip':store_path(archive_file),'status':'已生成','error':'','generated_at':stamp,
            'fetched_at':stamp,'generation_mode':'codex_builtin_six_image_gallery',
            'confirmed_dimensions':item['dimensions'],'image_operations':ops,'scene_theme':'Christmas',
            'desktop_folder':str(DESKTOP/folder_name),'prompts_file':store_path(target/'English_Prompts.txt'),
            'generation_tool':'Codex built-in image_gen','image_count':6,'qa_passed':True})
        if sku in {'CA-SD-09','CA-SD-10','CA-SD-11'}:
            group['reference_quality']='采购截图中的实选款缩略图'
            group['review_required']=True
            group['review_note']='原图仅能核对可见印花，整圈隐蔽印花和微小细节需运营终审。'
        result.append({'sku':sku,'id':row['id'],'name':row['product_name'],'files':files,
            'zip':store_path(archive_file),'desktop_folder':str(DESKTOP/folder_name),
            'prompts_file':str(DESKTOP/folder_name/'English_Prompts.txt')})
    (staging/'All_English_Prompts.txt').write_text('\n\n'.join(combined),encoding='utf-8')
    oldbatch=next(b for b in before['batches'] if b['id']==BATCH)
    previous={r['id']:r for r in oldbatch['rows']}
    for row in batch['rows']:
        old=previous[row['id']]
        if row['sku'] in TARGETS:
            assert {k:v for k,v in row.items() if k!='image_groups'}=={k:v for k,v in old.items() if k!='image_groups'}
        else:assert row==old
    assert {k:v for k,v in batch.items() if k!='rows'}=={k:v for k,v in oldbatch.items() if k!='rows'}
    assert [b for b in data['batches'] if b['id']!=BATCH]==[b for b in before['batches'] if b['id']!=BATCH]
    assert LEDGER.read_bytes()==original, 'Concurrent ledger update; keep generated files and reconcile first.'
    data['updated_at']=stamp
    temp=LEDGER.with_suffix('.json.sixgallery.tmp')
    temp.write_text(json.dumps(data,ensure_ascii=False,indent=2),encoding='utf-8')
    staging.rename(DESKTOP)
    os.replace(temp,LEDGER)
    assert json.loads(LEDGER.read_text())==data
    (OUT/'delivery_manifest.json').write_text(json.dumps(result,ensure_ascii=False,indent=2))
    (OUT/'All_English_Prompts.txt').write_text('\n\n'.join(combined),encoding='utf-8')
    print(json.dumps({'products':len(result),'images':120,'desktop':str(DESKTOP),'workbench_synced':True,
        'unchanged_existing_image_products':len(batch['rows'])-len(TARGETS),'backup':str(archive)},ensure_ascii=False))

if __name__=='__main__':
    products,waiting,problems=collect()
    print(json.dumps({'complete_products':len(products),'selected_images':sum(len(p['images']) for p in products),
        'waiting':waiting,'problems':problems},ensure_ascii=False))
    if '--contacts' in sys.argv:contacts(products)
    if '--publish' in sys.argv:
        assert not waiting and not problems
        publish(products)
