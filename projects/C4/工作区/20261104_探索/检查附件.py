from pathlib import Path
from playwright.sync_api import sync_playwright
from bs4 import BeautifulSoup
import tempfile,shutil,json,fitz
w=Path('/workspace/C4/工作区/20261104_探索');p=Path((w/'本题路径').read_text());f=next((p/'附件').glob('*.html'))
tmp=Path(tempfile.mkdtemp(prefix='c4_公交离线_'));shutil.copy(f,tmp/f.name)
results=[]
with sync_playwright() as pw:
 browser=pw.chromium.launch(headless=True,args=['--no-sandbox'])
 for width in [1280,390]:
  page=browser.new_page(viewport={'width':width,'height':900});requests=[]
  page.route('http**/*',lambda route: (requests.append(route.request.url),route.abort()))
  page.goto((tmp/f.name).as_uri());page.wait_for_timeout(150)
  data=page.evaluate('''()=>({width:innerWidth,scroll:document.documentElement.scrollWidth,body:document.querySelector('article').innerText.length,tables:document.querySelectorAll('article table').length,images:document.images.length,styles:[...document.querySelectorAll('link[rel=stylesheet],script')].length})''')
  assert data['scroll']<=width;assert data['tables']==2;assert data['images']==0;assert not requests
  page.screenshot(path=str(w/f'网页桌面{width}.png'))
  page.locator('table').first.scroll_into_view_if_needed();page.screenshot(path=str(w/f'网页表格{width}.png'))
  page.evaluate('window.scrollTo(0,document.body.scrollHeight)');page.screenshot(path=str(w/f'网页末尾{width}.png'))
  results.append(data);page.close()
 browser.close()
d=fitz.open(next((p/'附件').glob('*.pdf')));assert len(d)==108 and not d.is_encrypted
for page in d: page.get_pixmap(matrix=fitz.Matrix(.2,.2))
print(json.dumps({'网页离线':results,'外部请求':0,'PDF页数':len(d),'PDF全页渲染':'通过'},ensure_ascii=False))
(w/'附件检查结果.json').write_text(json.dumps(results,ensure_ascii=False))
