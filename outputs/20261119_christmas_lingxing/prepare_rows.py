import json
import re
from pathlib import Path

OUT=Path(__file__).resolve().parent
sku_audit=json.loads((OUT/'sku_source_audit.json').read_text())
supplier_audit=json.loads((OUT/'supplier_audit.json').read_text())
products=sku_audit['products']
suppliers={r['sku']:r for r in supplier_audit['rows']}
assert len(products)==len(suppliers)==33
assert not supplier_audit['missing_suppliers'] and not supplier_audit['missing_prices']
paired=[r for r in products if r.get('parent_sku')]
singles=sorted([r for r in products if not r.get('parent_sku')],key=lambda r:int(r['sku'].split('-')[-1]))
assert len(paired)==6 and len(singles)==27
assert [r['sku'] for r in singles]==[f'CA-SD-{n:02}' for n in range(1,28)]
rows=[]
sources=[]
for product in paired+singles:
    sku=product['sku']
    assert not re.search(r'[\u3400-\u9fff]',sku)
    source=suppliers[sku]
    links=product.get('supplier_links') or []
    assert len(links)==1,(sku,links)
    link=links[0]['url']
    assert re.fullmatch(r'https://detail\.1688\.com/offer/\d+\.html',link)
    cost=source['purchase_cost_cny']
    assert isinstance(cost,(int,float)) and cost>0
    cost=round(cost,2)
    model=product.get('parent_sku') or sku
    name=source['product_name']
    assert name and source['supplier_name']
    rows.append([model,sku,name,10,'cccady',cost,link,source['supplier_name'],cost])
    sources.append({'sku':sku,'model':model,'product_name':name,'supplier':source['supplier_name'],
        'cost_cny':cost,'supplier_link':link,'supplier_source':source.get('supplier_source'),
        'price_source':source.get('purchase_price_source'),'amazon_source':product['template_data']['path']})
assert len(set(r[1] for r in rows))==33
assert not(set(r[1] for r in rows)&set(sku_audit['excluded_parent_skus']))
payload={'rows':rows,'counts':{'sale_skus':33,'variation_children':6,'single_listings':27,'excluded_parent_rows':3},
    'template_defaults':{'关联数量1':10,'采购员':'cccady','source':'羽毛球胶带2店领星产品管理表V1.xlsx'},
    'sources':sources}
(OUT/'upload_rows.json').write_text(json.dumps(payload,ensure_ascii=False,indent=2))
print(json.dumps(payload['counts'],ensure_ascii=False))
