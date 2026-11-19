from pathlib import Path
from playwright.sync_api import sync_playwright
import json,shutil,tempfile,fitz
w=Path('/workspace/C4/工作目录/本轮避难规划核验');a=Path('/workspace/C4/题目收集/2026_1106_05/附件');h=next(a.glob('*.html'));res=[]
with sync_playwright() as p:
 b=p.chromium.launch(headless=True,args=['--no-sandbox'])
 for width in [1280,390]:
  page=b.new_page(viewport={'width':width,'height':900});page.route('http**/*',lambda r:r.abort());page.goto(h.as_uri());page.screenshot(path=str(w/f'HTML_{width}.png'))
  res.append({'width':width,**page.evaluate('''()=>({client:document.documentElement.clientWidth,scroll:document.documentElement.scrollWidth,tables:document.querySelectorAll('table').length,characters:document.querySelector('article').innerText.length,images:document.querySelectorAll('article img').length})''')});page.close()
 with tempfile.TemporaryDirectory() as td:
  copy=Path(td)/h.name;shutil.copy(h,copy);page=b.new_page();page.route('http**/*',lambda r:r.abort());page.goto(copy.as_uri());res.append({'isolated_offline_characters':page.locator('article').inner_text().__len__()});page.close()
 b.close()
for f in a.glob('*.pdf'):
 d=fitz.open(f);res.append({'file':f.name,'pages':len(d),'all_pages_text_readable':all(bool(x.get_text().strip()) or i in [1,3,5] for i,x in enumerate(d)),'encrypted':d.is_encrypted})
print(res);(w/'附件检查.json').write_text(json.dumps(res,ensure_ascii=False,indent=2))
