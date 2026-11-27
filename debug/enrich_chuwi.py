"""Refresh the existing catalogue's descriptions and enrich the requested fields."""
import json
import sys
import time
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parent.parent))
sys.stdout.reconfigure(errors='replace')
from bs4 import BeautifulSoup
from selenium import webdriver
from selenium.webdriver.support.ui import WebDriverWait
import scrap_chuwi as scraper

root=Path(__file__).resolve().parent.parent
rows=json.loads((root/'debug/chuwi_existing.json').read_text(encoding='utf-8'))
cache=root/'debug/chuwi_details'
cache.mkdir(exist_ok=True)
options=webdriver.ChromeOptions()
options.add_argument('--headless=new')
options.add_argument('--window-size=1440,1000')
driver=webdriver.Chrome(options=options)
driver.set_page_load_timeout(45)
try:
    for index,row in enumerate(rows,1):
        target=cache/(row['Reference']+'.json')
        if target.exists():
            continue
        print(f"[{index}/{len(rows)}] {row['Reference']}",flush=True)
        listing={'id':row['Reference'],'name':row['Name fr'],'url':row['Product Link'],
                 'price':row['prix reduit'] or row['Price Tax Inc'],
                 'original':row['Price Tax Inc'] if row['prix reduit'] else None,
                 'image':row['IMAGE DE COUVERTURE URL'] or ''}
        for attempt in range(2):
            try:
                driver.get(row['Product Link'])
                def loaded(d):
                    soup=BeautifulSoup(d.page_source,'html.parser')
                    return soup if str(scraper.read_schema(soup,'Product').get('sku',''))==row['Reference'] else False
                WebDriverWait(driver,45).until(loaded)
                headings=driver.find_elements('xpath',"//h5[normalize-space()='Product Description']")
                if headings:
                    driver.execute_script('arguments[0].scrollIntoView({block:"center"})',headings[0])
                time.sleep(1.5)
                soup=BeautifulSoup(driver.page_source,'html.parser')
                refreshed=scraper.product_row(soup,listing)
                data=scraper.read_schema(soup,'Product')
                payload={'row':refreshed,'schema':data}
                target.write_text(json.dumps(payload,ensure_ascii=False,indent=2),encoding='utf-8')
                break
            except Exception:
                if attempt: raise
finally:
    driver.quit()

enriched=[]
for row in rows:
    payload=json.loads((cache/(row['Reference']+'.json')).read_text(encoding='utf-8'))
    refreshed=payload['row']
    for field in ['Caractéristiques','Description','Product Category','GTIN (YOHO)','Reference Supplier']:
        row[field]=refreshed.get(field)
    row['Image URLs']=' | '.join(filter(None,(scraper.clean(v) for v in (row.get('Image URLs') or '').split(', '))))
    enriched.append(row)
(root/'debug/chuwi_enriched.json').write_text(json.dumps(enriched,ensure_ascii=False,indent=2),encoding='utf-8')
(root/'debug/chuwi_columns.json').write_text(json.dumps(scraper.COLUMNS,ensure_ascii=False),encoding='utf-8')
print('Refreshed all products.',flush=True)
