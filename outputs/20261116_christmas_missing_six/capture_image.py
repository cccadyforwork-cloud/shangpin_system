import json
import shutil
import sys
from pathlib import Path

ROOT=Path(__file__).parent
sku,index,source=sys.argv[1],int(sys.argv[2]),Path(sys.argv[3])
folder=ROOT/sku
jobs=json.loads((folder/'prompts.json').read_text())
job=jobs['jobs'][index-1]
target=folder/job['filename']
if target.exists():
    version=2
    while target.with_name(target.stem+f'_v{version}'+target.suffix).exists():
        version+=1
    target=target.with_name(target.stem+f'_v{version}'+target.suffix)
shutil.copy2(source,target)
manifest_path=folder/'manifest.json'
manifest=json.loads(manifest_path.read_text()) if manifest_path.exists() else {
    'sku':sku,'reference':jobs['reference'],'confirmed_size':jobs['size'],
    'source_kind':'1688 selected product image','generation_mode':'Codex built-in image_gen, one call per image',
    'images':[],
}
entry={'index':index,'path':str(target),'imagegen_original':str(source),'prompt':job['prompt'],'qa_status':'pending_review'}
manifest['images']=[item for item in manifest['images'] if item['index']!=index]+[entry]
manifest['images'].sort(key=lambda item:item['index'])
manifest_path.write_text(json.dumps(manifest,ensure_ascii=False,indent=2))
print(target)
