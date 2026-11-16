import json
import math
import hashlib
from pathlib import Path
from functools import lru_cache
import openpyxl
from PIL import Image, ImageDraw, ImageFont

ROOT = Path('/Users/cc/Documents/GitHub/shangpin_system')
OUT = Path(__file__).parent
ATT = Path('/Users/cc/Library/Containers/com.tencent.xinWeChat/Data/Documents/xwechat_files/wxid_w8kup0qd3ph512_efbd/temp/drag/退货翻新新旧SKU贴标清单_柔和配色预览.xlsx')
ledger = json.loads((ROOT/'data/refurb_batch_workbench/ledger.json').read_text())
cady = next(b for b in ledger['batches'] if b['id'] == 'cady退货翻新')
nov = next(b for b in ledger['batches'] if b['id'].startswith('2026-11-05'))

@lru_cache(None)
def children(rel):
    if not rel or not (ROOT/rel).exists(): return []
    w = openpyxl.load_workbook(ROOT/rel, read_only=True, data_only=True)
    s = next((w[n] for n in ('Template', '模板') if n in w.sheetnames), None)
    if s is None: w.close(); return []
    hs = next(s.iter_rows(min_row=5, max_row=5, values_only=True))
    result=[]
    for row in s.iter_rows(min_row=7, max_row=min(s.max_row or 60,60), values_only=True):
        record={str(h):row[i] for i,h in enumerate(hs) if h is not None and i<len(row)}
        if any(k.startswith('parentage_level') and str(v).lower()=='child' for k,v in record.items()):
            result.append({'sku':record.get('contribution_sku#1.value'), 'attributes':{k:v for k,v in record.items() if v is not None and k.startswith(('color[','size[','set_name['))}})
    w.close()
    return result

by_sku={}
for r in cady['rows']:
    for child in children(r.get('output_file','')):
        by_sku[child['sku']]=(r,child)

def norm(s): return ''.join(c.lower() for c in str(s) if c.isalnum())

def group_for(row, child, old_sku=''):
    gs=row.get('image_groups',{})
    if old_sku in gs: return old_sku, gs[old_sku]
    if len(gs)==1: return next(iter(gs.items()))
    sku=child.get('sku','') or ''
    label=None
    for stem,labels in {
        'TTCA-FaceMask-':{'DarkSet':'深色组','BrightSet':'亮色组'},
        'TTCA-CamoMask-':{'GreenCamo':'绿色迷彩','BlueCamo':'蓝色迷彩'},
        'TTCA-NeckGaiter-':{'DarkSet':'深色组','LightSet':'浅色组'},
        'TTCA-GradientSleeve-':{'PinkYellow':'粉黄渐变','BluePink':'蓝粉渐变','BlueYellow':'蓝黄渐变'},
        'TTCA-HairTie-':{'DoubleArc-Gold':'双弧几何款 / 金色','Bow-Silver':'蝴蝶结款 / 银色','Bow-Gold':'蝴蝶结款 / 金色','DoubleArc-Silver':'双弧几何款 / 银色'},
        'TTCA-DogToy-':{'BallSet-2pcs':'2件套球形组合','MixedSet-3pcs':'3件套混合组合','RopeKnot-1pc':'1件装长条绳结'},
    }.items():
        if sku.startswith(stem):label=labels.get(sku[len(stem):])
    if label:
        match=next(((k,g) for k,g in gs.items() if g.get('label')==label),None)
        if match:return match
    targets=[norm(x) for x in child.get('attributes',{}).values()]
    ranked=sorted(gs.items(), key=lambda kv: sum(norm(kv[1].get('label',''))==x or (len(x)>2 and x in norm(kv[1].get('label',''))) for x in targets),reverse=True)
    return ranked[0] if ranked else ('',{})

@lru_cache(None)
def white_score(rel):
    try:
        with Image.open(ROOT/rel) as im:
            im=im.convert('RGB');im.thumbnail((160,160));w,h=im.size
            pixels=list(im.getdata()); whites=sum(min(p)>240 for p in pixels)/len(pixels)
            edge=[im.getpixel((x,y)) for y in range(h) for x in range(w) if x<4 or y<4 or x>=w-4 or y>=h-4]
            border=sum(min(p)>240 for p in edge)/len(edge)
        return 0.72*border+0.28*whites
    except (OSError,ValueError): return -1

def candidates(row,child,old=''):
    key,g=group_for(row,child,old)
    refs=g.get('reference_files',[])
    special=[p for p in g.get('generated_files',[]) if '白底' in p]
    pool=list(dict.fromkeys(special+refs))
    scored=[]
    for i,p in enumerate(pool):
        if (ROOT/p).exists(): scored.append({'path':str(ROOT/p),'relative':p,'score':round(white_score(p)+(0.15 if p in special else 0)+(0.035 if i==len(special) else 0),4)})
    scored.sort(key=lambda x:x['score'],reverse=True)
    return key,scored

w=openpyxl.load_workbook(ATT,data_only=False)
s=w['仓库贴标清单']
cady_rows=[];missing=[]
for i in range(2,82):
    vals=[s.cell(i,j).value for j in range(1,11)]
    hit=by_sku.get(vals[0])
    if hit is None:
        hit=(next((r for r in cady['rows'] if r.get('row_number')==vals[9]),{}),{'sku':vals[0],'attributes':{}})
        missing.append({'row':i,'sku':vals[0]})
    if vals[0]=='TTCA-TweezerSet-4pcs':
        hit=(next(r for r in cady['rows'] if r['id']=='ROW-53'),{'sku':vals[0],'attributes':{}})
    row,child=hit
    key,imgs=candidates(row,child,vals[1])
    cady_rows.append({'excel_row':i,'values':vals,'row_id':row.get('id'),'group':key,'images':imgs,'selected':imgs[0]['path'] if imgs else None})
header=[s.cell(1,j).value for j in range(1,11)]
styles={'header':[s.cell(1,j).fill.fgColor.rgb for j in range(1,11)],'body':[s.cell(2,j).fill.fgColor.rgb for j in range(1,11)],'widths':[s.column_dimensions[openpyxl.utils.get_column_letter(j)].width for j in range(1,11)]}
notes=[[c.value for c in r] for r in w['整理说明'].iter_rows()]
w.close()

source=ROOT/'data/refurb_batch_workbench/source_sheets/2026-11-05_2店退货翻新_SP_KCC.xlsx'
w=openpyxl.load_workbook(source,read_only=True,data_only=True)
original=[{'row_number':i,'sku':r[0],'name':r[1],'quantity':r[2],'link':r[3],'group':r[5]} for i,r in enumerate(w.active.iter_rows(min_row=2,values_only=True),2) if r[0]]
w.close()
explicit={
 'SP-06-01':'CA-Spoon-Sakura-2P','SP-07-01':'CA-Spoon-Rose-2P','SP-08-01':'CA-Spoon-Daisy-2P','SP-09-01':'CA-Spoon-Heart-2P','SP-10-01':'CA-Spoon-WoodHandle-3P',
 'KCC-ZD1-150':'CA-CableTies-Black-150mm','KCC-ZD1-200':'CA-CableTies-Black-200mm',
 'KCC-ZDCWW-LANBAI':'CA-PetBowls-BlueWhite-2P','KCC-ZDCWW-LANHEI':'CA-PetBowls-BlueBlack-2P','KCC-ZDCWW-LANLV':'CA-PetBowls-BlueGreen-2P'}
drafts={'KCC-FD6872SL-1':'outputs/20261110_refurb_supplement/待补资料/石珠弹力手链6毫米V1.xlsx','KCC-WFB-90L':'outputs/20261110_refurb_batch3/待补资料/无纺布收纳袋灰色90升V1.xlsx'}
names={'CA-Spoon-Sakura-2P':'勺子-樱花-2件装','CA-Spoon-Rose-2P':'勺子-玫瑰-2件装','CA-Spoon-Daisy-2P':'勺子-雏菊-2件装','CA-Spoon-Heart-2P':'勺子-心形-2件装','CA-Spoon-WoodHandle-3P':'勺子-木柄-3件装','CA-CableTies-Black-150mm':'扎带-黑色-150毫米','CA-CableTies-Black-200mm':'扎带-黑色-200毫米','CA-PetBowls-BlueWhite-2P':'折叠宠物碗-蓝白-2件装','CA-PetBowls-BlueBlack-2P':'折叠宠物碗-蓝黑-2件装','CA-PetBowls-BlueGreen-2P':'折叠宠物碗-蓝绿-2件装','CA-Sicker-White4':'垃圾桶表情贴纸-白色-四种表情一套'}
nov_rows=[]
for orig in original:
    old=orig['sku']
    row=next((r for r in nov['rows'] if any(x.get('sku')==old for x in r.get('source_items',[]))),None)
    status='正式模板已生成；上传状态待运营核对'
    child={};new=None
    if row:
        cs=children(row.get('output_file',''))
        if cs:
            new=explicit.get(old,cs[0]['sku'] if len(cs)==1 else None)
            child=next((c for c in cs if c['sku']==new),{})
            assert child, (old,new)
        elif old in drafts:
            child=children(drafts[old])[0];new=child['sku'];status='草稿，暂勿贴标：尚未生成正式上传表'
        else: status='待建立2店新SKU，暂勿贴标'
    else:
        row=next((r for r in cady['rows'] if r.get('source_msku')==old),{})
        status='11.05原清单保留项；当前归Cady批次，2店SKU未建立，暂勿贴标'
    photo_row=row
    photo_child=child
    if not row.get('image_groups'):
        prior=next((x for x in cady_rows if x['values'][1]==old),None)
        if prior:
            photo_row,photo_child=by_sku[prior['values'][0]]
    key,imgs=candidates(photo_row,photo_child,old)
    if old=='SP-06-01':key,imgs=candidates(photo_row,photo_child,'')
    nov_rows.append({'values':[new,old,orig['quantity'],None,names.get(new,orig['name']),orig['name'],status,orig['link'],None,orig['row_number']], 'source':orig,'row_id':row.get('id'),'group':key,'images':imgs,'selected':imgs[0]['path'] if imgs else None})

result={'attachment':str(ATT),'cady':{'header':header,'rows':cady_rows,'notes':notes,'styles':styles},'nov5':{'header':header[:-1]+['原清单行号'],'rows':nov_rows},'unmatched_cady_skus':missing}

def select_number(record, number):
    suffix=f'-{number:02}.jpg'
    match=next((x for x in record['images'] if x['path'].endswith(suffix)),None)
    if match:record['selected']=match['path']

def add_note(record, text):
    old=record['values'][6] or ''
    record['values'][6]=old+('；' if old else '')+text

for r in cady_rows:
    sku=r['values'][0]
    if sku.startswith('TTCA-HairClip-'):
        p=OUT/'assets/hairclip_set-white.png'
        if p.exists():r['selected']=str(p)
        add_note(r,'图片展示原4件套，按新品名颜色拆分；不表示每个新SKU均为4件装')
        if sku.endswith('Pink'):add_note(r,'原参考图未能确认粉色，先核对实物颜色再贴标')
    if sku=='TTCA-KitchenSpatula-Black':add_note(r,'参考图为绿色，原表SKU及新品名为黑色，贴标前必须核对实物颜色')
    if sku.startswith('TTCA-YogaUnderwear-'):select_number(r,5)
    if sku=='TTCA-CottonUnderwear-M-5pcs':select_number(r,6)
    if sku=='TTCA-ResistanceBand-Multicolor-5pcs':select_number(r,2)
    if sku=='TTCA-NeckGaiter-DarkSet' or sku=='TTCA-NeckGaiter-LightSet':select_number(r,6)
    if sku=='TTCA-CamoMask-BlueCamo':select_number(r,2)
    if sku=='TTCA-SewingKit-27pcs':select_number(r,2)
    if sku=='TTCA-TweezerSet-4pcs':add_note(r,'图片为部分镊子组件参考，四种旧SKU各取1件组合成新4件套')
    if sku=='TTCA-DogToy-RopeKnot-1pc':select_number(r,5)
    if sku=='TTCA-CapybaraKeychain-3pcs':select_number(r,2)

for r in nov_rows:
    old=r['values'][1]
    if old=='KCC-FD6872SL-1':
        p=OUT/'assets/bracelet-white.png'
        if p.exists():r['selected']=str(p)
    if old=='KCC-WFB-90L':
        p=OUT/'assets/storagebag-white.png'
        if p.exists():r['selected']=str(p)
    if old=='SP-10-01':
        select_number(r,2)
        add_note(r,'原参考图只展示叉和勺，3件套实际包含物需核对实物后再贴标')
    if old=='KCC-MZSN-HEI':select_number(r,2)
    if old=='SP-BINGXIU-lan02':add_note(r,'同原SKU在Cady表对应TTCA-GradientSleeve-BlueYellow，本表图片只作款式参考')
    if old=='KCC-WXZJ-1':add_note(r,'Cady表对应TTCA-IncenseHolder-1pc，不自动作为2店新SKU使用')
    if old=='KCC-xieba-5se':add_note(r,'参考图只作混色款式识别，每套实物支数未确认')
    if old=='SP-zhijiache-1':add_note(r,'原链接进入验证页，缺少可核实商品图，待补实物图')

thumb_dir=OUT/'assets/thumbnails';thumb_dir.mkdir(parents=True,exist_ok=True)
for section in ('cady','nov5'):
    for r in result[section]['rows']:
        p=r['selected']
        if not p:continue
        target=thumb_dir/(hashlib.sha256(p.encode()).hexdigest()[:18]+'.jpg')
        with Image.open(p) as im:
            im=im.convert('RGB');im.thumbnail((360,360))
            im.save(target,quality=90,optimize=True)
            r['image_size']=list(im.size)
        r['thumbnail']=str(target)

(OUT/'data.json').write_text(json.dumps(result,ensure_ascii=False,indent=2))

# Review sheets only: these thumbnails are for visual inspection, not deliverable assets.
font=ImageFont.truetype('/System/Library/Fonts/Supplemental/Arial.ttf',13)
for section in ('cady','nov5'):
    rows=result[section]['rows']
    for start in range(0,len(rows),20):
        page=rows[start:start+20];canvas=Image.new('RGB',(1100,math.ceil(len(page)/5)*220),'#eee');draw=ImageDraw.Draw(canvas)
        for n,r in enumerate(page):
            x=(n%5)*220;y=(n//5)*220
            if r['selected']:
                with Image.open(r['selected']) as im:
                    im=im.convert('RGB');im.thumbnail((210,170));canvas.paste(im,(x+(220-im.width)//2,y))
            txt=f'{start+n+1}: {r["values"][0] or "PENDING"}'
            draw.text((x+3,y+172),txt[:29],font=font,fill='black')
            draw.text((x+3,y+192),r['values'][1][:29],font=font,fill='black')
        canvas.save(OUT/f'review-{section}-{start//20+1}.jpg')
print(json.dumps({'cady_rows':len(cady_rows),'nov5_rows':len(nov_rows),'missing_cady_sku_matches':missing,'missing_images':{k:[(i+1,r['values'][:2]) for i,r in enumerate(result[k]['rows']) if not r['selected']] for k in ('cady','nov5')}},ensure_ascii=False))

for start in range(0,len(cady_rows),10):
    page=cady_rows[start:start+10];canvas=Image.new('RGB',(1200,len(page)*165),'#eee');draw=ImageDraw.Draw(canvas)
    for n,r in enumerate(page):
        row=next((x for x in cady['rows'] if x['id']==r['row_id']),{})
        g=row.get('image_groups',{}).get(r['group'],{})
        paths=list(dict.fromkeys(g.get('reference_files',[])[:2]+g.get('generated_files',[])[:2]))
        draw.text((3,n*165+3),f'{start+n+1} '+str(r['values'][0]),font=font,fill='black')
        for m,p in enumerate(paths):
            if (ROOT/p).exists():
                with Image.open(ROOT/p) as im:
                    im=im.convert('RGB');im.thumbnail((220,140));canvas.paste(im,(260+m*235+(220-im.width)//2,n*165))
                draw.text((260+m*235,n*165+143),str(m+1)+': '+Path(p).name[:23],font=font,fill='black')
    canvas.save(OUT/f'alternatives-cady-{start//10+1}.jpg')
