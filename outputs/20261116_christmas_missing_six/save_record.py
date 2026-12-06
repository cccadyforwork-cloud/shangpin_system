from pathlib import Path
import json,sys,shutil,hashlib
from PIL import Image
OUT=Path(__file__).parent
sku,idx,source,qa=sys.argv[1:5];i=int(idx)
d=OUT/sku;ps=json.loads((d/'prompts.json').read_text());ps=ps['jobs'] if isinstance(ps,dict) else ps;dest=d/(ps[i-1].get('file') or ps[i-1]['filename'])
if dest.exists():
 old=d/'discarded';old.mkdir(exist_ok=True);shutil.move(dest,old/(dest.stem+'-previous.png'))
shutil.copy2(source,dest)
m=json.loads((d/'manifest.json').read_text());m['files']=[x for x in m['files'] if x['index']!=i]
im=Image.open(dest);entry={'index':i,'path':str(dest),'generated_original':source,'pixels':list(im.size),'sha256':hashlib.sha256(dest.read_bytes()).hexdigest(),'qa':qa,'status':'passed'}
m['files'].append(entry);m['files'].sort(key=lambda x:x['index']);m['qa'][str(i)]=qa;m['completed']=len(m['files'])==6
(d/'manifest.json').write_text(json.dumps(m,ensure_ascii=False,indent=2))
print(f'Saved {sku} {i:02d}: {im.size}, total {len(m["files"])}/6')
