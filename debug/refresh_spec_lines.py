"""Read technical field boundaries without guessing them from flattened prose."""
import json,sys,time
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parent.parent))
import scrap_chuwi as s
from selenium import webdriver
from selenium.webdriver.support.ui import WebDriverWait
from bs4 import BeautifulSoup
root=Path(__file__).resolve().parent.parent
cache=root/'debug/chuwi_details'
todo=[]
for path in cache.glob('*.json'):
    raw=json.loads(path.read_text(encoding='utf-8'))
    if len(raw['row']['Description'])>300 and 'description_lines' not in raw:
        todo.append((path,raw))
o=webdriver.ChromeOptions();o.add_argument('--headless=new');o.add_argument('--window-size=1440,1000')
d=webdriver.Chrome(options=o);d.set_page_load_timeout(45)
try:
    for i,(path,raw) in enumerate(todo,1):
        print(f'[{i}/{len(todo)}] {path.stem}',flush=True)
        d.get(raw['row']['Product Link'])
        WebDriverWait(d,45).until(lambda x: str(s.read_schema(BeautifulSoup(x.page_source,'html.parser'),'Product').get('sku',''))==path.stem)
        headings=d.find_elements('xpath',"//h5[normalize-space()='Product Description']")
        if headings:d.execute_script('arguments[0].scrollIntoView({block:"center"})',headings[0])
        time.sleep(1.5)
        soup=BeautifulSoup(d.page_source,'html.parser')
        raw['description_lines']=s.description_lines(soup)
        path.write_text(json.dumps(raw,ensure_ascii=False,indent=2),encoding='utf-8')
finally:d.quit()
