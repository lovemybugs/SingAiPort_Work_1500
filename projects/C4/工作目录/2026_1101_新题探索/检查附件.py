from pathlib import Path
from playwright.sync_api import sync_playwright
import json,pymupdf
base=Path('/workspace/C4/工作目录/2026_1101_新题探索');att=Path('/workspace/C4/题目收集/2026_1101_02/附件')
results=[]
with sync_playwright() as p:
 browser=p.chromium.launch(headless=True,args=['--no-sandbox'])
 for width in [1280,390]:
  context=browser.new_context(viewport={'width':width,'height':900},offline=True)
  context.route('http://**',lambda route:route.abort());context.route('https://**',lambda route:route.abort())
  page=context.new_page()
  for f in sorted(att.glob('*.html')):
   page.goto(f.as_uri(),wait_until='load')
   data=page.evaluate('''() => ({scroll:document.documentElement.scrollWidth,client:document.documentElement.clientWidth,body:document.querySelector('article').innerText.length,images:[...document.images].map(i=>({src:i.src,ok:i.complete&&i.naturalWidth>0})),overflow:[...document.querySelectorAll('article *')].filter(e=>e.getBoundingClientRect().right>window.innerWidth+1).map(e=>e.tagName).slice(0,20)})''')
   page.screenshot(path=str(base/'核读图'/f'{f.stem}_{width}.png'),full_page=True)
   assert data['scroll']<=data['client'] and not data['overflow'],data
   for a in page.locator('article a').all():
    href=a.get_attribute('href')
    if not href.startswith('http'):assert (att/href).is_file()
   results.append({'file':f.name,'width':width,'offline':True,**data})
  context.close()
 browser.close()
doc=pymupdf.open(next(att.glob('*.pdf')))
for page in doc:page.get_pixmap(matrix=pymupdf.Matrix(.15,.15))
results.append({'pdf_pages':len(doc),'all_pages_rendered':True,'encrypted':doc.is_encrypted,'bytes':next(att.glob('*.pdf')).stat().st_size})
(base/'附件检查.json').write_text(json.dumps(results,ensure_ascii=False,indent=2))
print(json.dumps(results,ensure_ascii=False,indent=2))
