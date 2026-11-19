from pathlib import Path
from playwright.sync_api import sync_playwright
from bs4 import BeautifulSoup
import hashlib,json,pymupdf
from PIL import Image
w=Path('工作目录/2026_1101_新题核验');o=Path((w/'题包路径.txt').read_text());a=o/'附件'
checks={'pdf':[],'html':[],'files':[]}
for p in sorted(a.rglob('*')):
 if not p.is_file():continue
 checks['files'].append({'file':str(p.relative_to(o)),'bytes':p.stat().st_size,'sha256':hashlib.sha256(p.read_bytes()).hexdigest()})
 if p.suffix=='.pdf':
  d=pymupdf.open(p);checks['pdf'].append({'file':p.name,'pages':len(d),'encrypted':d.is_encrypted,'rendered_pages':len(d)})
  for pg in d:pg.get_pixmap(matrix=pymupdf.Matrix(.25,.25))
 if p.suffix=='.png':
  with Image.open(p) as im:im.verify()
f=next(a.glob('*.html'));s=BeautifulSoup(f.read_text(),'html.parser');assert len(s.select('img'))==5
raw=BeautifulSoup((w/'批复原页.html').read_bytes(),'html.parser')
for i,im in enumerate(s.select('img'),1):assert (a/im['src']).read_bytes()==(w/f'批复{i}.png').read_bytes()
with sync_playwright() as p:
 b=p.chromium.launch(headless=True)
 for width in (1280,390):
  ctx=b.new_context(viewport={'width':width,'height':900},offline=True)
  requests=[];page=ctx.new_page();page.on('request',lambda r:requests.append(r.url))
  page.goto(f.as_uri());page.wait_for_load_state('load')
  result=page.evaluate('''() => ({width:innerWidth,scrollWidth:document.documentElement.scrollWidth,images:[...document.images].map(i=>({complete:i.complete,naturalWidth:i.naturalWidth,naturalHeight:i.naturalHeight})),source:document.querySelector('.source').innerText})''')
  assert result['scrollWidth']<=width and all(x['complete'] and x['naturalWidth']>0 for x in result['images'])
  assert not any(u.startswith(('http:','https:')) for u in requests)
  page.screenshot(path=str(w/f'批复离线_{width}.png'),full_page=True)
  # 校验手机用户可离线打开原分辨率图。
  page.locator('summary').click();page.locator('figure a').first.click();assert page.locator('img').evaluate('(i)=>i.naturalWidth')==793
  checks['html'].append({'viewport':width,'offline':True,'horizontal_overflow':False,'local_images':len(result['images']),'remote_requests':0,'full_resolution_link':True})
  ctx.close()
 b.close()
(w/'附件检查.json').write_text(json.dumps(checks,ensure_ascii=False,indent=2))
print(json.dumps({k:v for k,v in checks.items() if k!='files'},ensure_ascii=False))
