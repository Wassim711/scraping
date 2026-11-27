"""Apply the final extraction rules to cached source descriptions."""
import json
import re
import sys
from collections import Counter
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parent.parent))
import scrap_chuwi as s
root=Path(__file__).resolve().parent.parent
rows=json.loads((root/'debug/chuwi_existing.json').read_text(encoding='utf-8'))
for row in rows:
    raw=json.loads((root/'debug/chuwi_details'/(row['Reference']+'.json')).read_text(encoding='utf-8'))
    detail=raw['row']
    desc=detail['Description']
    category=s.product_category(row['Name fr'],row['Catégorie'] or '')
    gtin,notes=s.source_gtin(raw['schema'])
    specs=s.extract_text_specs(row['Name fr'],desc,category,{
        'brand':'Chuwi','sku':row['Reference'],'gtin':gtin,'product type':category},source_lines=raw.get('description_lines'))
    # Keep conflicts visible while retaining the title's sold configuration.
    title_os=re.search(r'(?:Win(?:dows?)?\s*11)\s*(Pro|Home)',row['Name fr'],re.I)
    source_os=specs.get('source operating system') or specs.get('source os')
    if title_os and source_os and title_os[1].lower() not in source_os.lower():
        notes += '; Operating system differs between title and description; title configuration retained'
    row.update({'Description':desc,'Caractéristiques':' | '.join(f'{k}:{v}' for k,v in specs.items()),
                'Product Category':category,'GTIN':gtin,'Specification Notes':notes,
                'Reference Supplier':detail.get('Reference Supplier') or specs.get('model reference','')})
    row['Image URLs']=' | '.join(filter(None,(s.clean(v) for v in (row.get('Image URLs') or '').split(', '))))
    assert row['Caractéristiques'].startswith('brand:Chuwi | sku:')
    assert ', https://' not in row['Image URLs']
    assert all(':' in part for part in row['Caractéristiques'].split(' | '))
    if category in ('Mice','Keyboards','Power Adapters','Laptop Bags'):
        assert 'processor:' not in row['Caractéristiques']
assert len(rows)==55 and len({r['Reference'] for r in rows})==55
(root/'debug/chuwi_enriched.json').write_text(json.dumps(rows,ensure_ascii=False,indent=2),encoding='utf-8')
(root/'debug/chuwi_columns.json').write_text(json.dumps(s.COLUMNS,ensure_ascii=False),encoding='utf-8')
print(Counter(r['Product Category'] for r in rows))
print('GTINs accepted:',sum(bool(r['GTIN']) for r in rows))
print('Specifications per product:', min(len(r['Caractéristiques'].split(' | ')) for r in rows),'-',max(len(r['Caractéristiques'].split(' | ')) for r in rows))
