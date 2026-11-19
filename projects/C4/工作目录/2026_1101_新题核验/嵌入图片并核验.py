from pathlib import Path
from bs4 import BeautifulSoup
from playwright.sync_api import sync_playwright
import base64,hashlib,json,shutil,tempfile
w=Path('工作目录/2026_1101_新题核验');o=Path('题目收集/2026_1101_03');a=o/'附件';f=next(a.glob('*.html'))
s=BeautifulSoup(f.read_text(),'html.parser');text_before=s.get_text();originals=[]
for i,img in enumerate(s.select('img'),1):
 data=(a/img['src']).read_bytes()
 assert data==(w/f'批复{i}.png').read_bytes()
 originals.append(data);img['src']='data:image/png;base64,'+base64.b64encode(data).decode('ascii')
 if img.parent.name=='a':img.parent.unwrap()
assert text_before==s.get_text()
f.write_text(str(s))
# 验证单独的HTML，不让同目录资源掩盖外部依赖。
results=[]
with tempfile.TemporaryDirectory(prefix='c4_html_embedded_') as temp:
 single=Path(temp)/f.name;shutil.copyfile(f,single)
 with sync_playwright() as p:
  b=p.chromium.launch(headless=True)
  for width in [1280,390]:
   c=b.new_context(viewport={'width':width,'height':900},offline=True);page=c.new_page();requests=[]
   page.on('request',lambda r:requests.append(r.url))
   page.goto(single.as_uri());page.locator('summary').click()
   imgs=page.locator('img').evaluate_all('(imgs)=>imgs.map(i=>({complete:i.complete,w:i.naturalWidth,h:i.naturalHeight,embedded:i.src.startsWith("data:image/png;base64,")}))')
   assert len(imgs)==5 and all(i['complete'] and i['w']==793 and i['h']==1121 and i['embedded'] for i in imgs)
   assert page.evaluate('document.documentElement.scrollWidth<=innerWidth')
   assert all(u==single.as_uri() or u.startswith('data:') for u in requests)
   page.screenshot(path=str(w/f'图片内嵌验证_{width}.png'),full_page=True)
   results.append({'width':width,'isolated_html':True,'offline':True,'embedded_images':5,'external_dependencies':0,'horizontal_overflow':False})
   c.close()
  b.close()
for img,raw in zip(BeautifulSoup(f.read_text(),'html.parser').select('img'),originals):assert base64.b64decode(img['src'].split(',',1)[1],validate=True)==raw
# 原始下载图片仍在题包外的工作目录，移除输入中的重复副本。
for i in range(1,6):(a/'批复正文图片'/f'批复正文第{i}页.png').unlink()
(a/'批复正文图片').rmdir()
p=o/'题目.md';t=p.read_text().replace('附件共3份材料，另有第2份网页正文所需的5张本地扫描图片。','附件共3份材料，第2份HTML已内嵌全部5张扫描图片，无需配套图片文件。').replace('图片在“附件/批复正文图片/”，须与HTML一并提供。','5张图片以Base64 data URI直接嵌入HTML，单个HTML文件即可完整离线阅读。');p.write_text(t)
p=o/'出题记录.md';t=p.read_text().replace('原图按原顺序全部本地化，置于同页“批复扫描正文”折叠区，可点击打开原分辨率。','原图按原顺序以Base64 data URI全部嵌入HTML，置于同页“批复扫描正文”折叠区，保留原分辨率，可使用浏览器缩放核对。').replace('- 本地图片目录：附件/批复正文图片/。5张图片的完整URL依原文顺序如下：','- 5张PNG已内嵌，不再外置图片目录；以下名称用于标识原始图片来源，不表示另交文件。完整URL依原文顺序如下：').replace('实际2份PDF、1份整理HTML、5张必需PNG；','实际2份PDF、1份整理HTML（内嵌5张原始PNG）；').replace('展开扫描区及点击本地原尺寸图片成功。','展开扫描区成功。后续图片内嵌修订又将HTML单独复制到无配套资源的临时目录，在相同两种视口和offline模式下复核，全部5图加载、无外部依赖、无横向溢出；Base64解码字节与原图逐一相同。').replace('扫描图在手机可另开原尺寸核对，','扫描图保留原分辨率，可在手机通过浏览器缩放核对，').replace('附件目录仅公开输入及图片资源；','附件目录仅3份公开输入，图片已内嵌HTML；')
start=t.index('## 附件完整性指纹');end=t.index('## 本轮登记',start)
fingerprints='## 附件完整性指纹\n\n以下为图片内嵌修订后的输入文件指纹：\n\n'
files=[]
for item in sorted(a.iterdir()):
 raw=item.read_bytes();sha=hashlib.sha256(raw).hexdigest();fingerprints+=f'- 附件/{item.name}；{len(raw)}字节；SHA-256 `{sha}`。\n\n';files.append({'file':str(item.relative_to(o)),'bytes':len(raw),'sha256':sha})
t=t[:start]+fingerprints+t[end:]
t+='\n## 图片内嵌修订\n\n按用户要求将全部5张原始PNG以正确MIME类型的Base64 data URI嵌入HTML，移除指向外置图片的链接和重复图片目录，正文、考点及标准答案未改。已同步题目附件清单和本记录；题目编号、名称和核心任务不变，沿用题单中2026_1101_03登记。项目《html风格.md》已增加图片内嵌及单文件隔离离线检查要求。两种视口的独立HTML离线检查通过；解码后图片字节与原件相同。\n'
p.write_text(t)
check=json.loads((w/'附件检查.json').read_text());check['html']=results;check['files']=files;(w/'附件检查.json').write_text(json.dumps(check,ensure_ascii=False,indent=2))
print(json.dumps({'html_bytes':f.stat().st_size,'checks':results,'input_files':len(files)},ensure_ascii=False))
