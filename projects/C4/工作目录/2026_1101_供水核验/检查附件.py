from pathlib import Path
from playwright.sync_api import sync_playwright
from bs4 import BeautifulSoup
import json
w=Path(__file__).parent;att=Path((w/'题包路径').read_text())/'附件'
results=[]
with sync_playwright() as p:
 browser=p.chromium.launch(headless=True,args=['--no-sandbox'])
 for f in sorted(att.glob('*.html')):
  for width in [1280,390]:
   page=browser.new_page(viewport={'width':width,'height':900},offline=True)
   page.goto(f.as_uri());page.wait_for_load_state('load')
   result=page.evaluate('''()=>({scroll:document.documentElement.scrollWidth,client:document.documentElement.clientWidth,paragraphs:document.querySelectorAll('section p').length,images:[...document.images].map(i=>({src:i.getAttribute('src'),loaded:i.complete&&i.naturalWidth>0})),text:document.querySelector('section').innerText.length})''')
   result.update(file=f.name,width=width,offline=True);assert result['scroll']<=result['client'];assert all(x['loaded'] for x in result['images'])
   for a in BeautifulSoup(f.read_text(),'html.parser').select('a[href]'):
    if not a['href'].startswith(('https://','http://')):assert (f.parent/a['href']).exists()
   page.screenshot(path=str(w/(f.stem+f'_{width}.png')),full_page=True)
   results.append(result);page.close()
 browser.close()
(w/'浏览检查.json').write_text(json.dumps(results,ensure_ascii=False,indent=2))
print(json.dumps(results,ensure_ascii=False))
