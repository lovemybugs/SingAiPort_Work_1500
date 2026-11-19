from pathlib import Path
from bs4 import BeautifulSoup
from playwright.sync_api import sync_playwright
import re,shutil,json
root=Path('题目收集/2026_1109_02');work=Path('.work/2026_1109_02_修订');solo=Path('/tmp/question-revised-offline');solo.mkdir(exist_ok=True)
results=[]
with sync_playwright() as pw:
 browser=pw.chromium.launch(headless=True,args=['--no-sandbox']);page=browser.new_page()
 page.route('http://**',lambda r:r.abort());page.route('https://**',lambda r:r.abort())
 for i,src in enumerate(sorted((root/'附件').glob('*.html'))):
  dest=solo/f'{i}.html';shutil.copy2(src,dest)
  soup=BeautifulSoup(src.read_text(),'html.parser');expected=re.sub(r'\s+','',soup.article.get_text())
  for width in [1280,390]:
   page.set_viewport_size({'width':width,'height':900});page.goto(dest.as_uri())
   actual=re.sub(r'\s+','',page.locator('article').text_content());assert actual==expected,src.name
   assert page.evaluate('document.documentElement.scrollWidth <= innerWidth'),src.name
   page.screenshot(path=str(work/f'附件{i}_{width}.png'))
   if '评估办理流程' in src.name:
    page.locator('article').evaluate('(e)=>window.scrollTo(0,e.scrollHeight)');page.screenshot(path=str(work/f'样张_{width}.png'))
  results.append({'file':src.name,'text_chars':len(expected),'desktop':True,'mobile':True,'offline':True})
 browser.close()
(work/'浏览检查.json').write_text(json.dumps(results,ensure_ascii=False,indent=2))
print(json.dumps(results,ensure_ascii=False))
