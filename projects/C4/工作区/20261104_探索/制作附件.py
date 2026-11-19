from pathlib import Path
from bs4 import BeautifulSoup
from urllib.parse import urljoin
import shutil,re,hashlib
w=Path('/workspace/C4/工作区/20261104_探索');p=Path((w/'本题路径').read_text());a=p/'附件'
shutil.copyfile(w/'中山2021.pdf',a/'中山市2021年度公共交通发展补贴项目绩效重点评价报告.pdf')
s=BeautifulSoup((w/'财政部原网页.html').read_bytes(),'html.parser');d=s.select_one('.my_doccontent'); original=re.sub(r'\s+','',d.get_text())
url='https://tzps.mof.gov.cn/guizhangzhidu/202003/t20200318_3484700.htm'
for tag in d.find_all(True):
 keep={k:v for k,v in tag.attrs.items()if k in ['rowspan','colspan','href','src','alt']};tag.attrs=keep
 if tag.name=='a':tag['href']=urljoin(url,tag.get('href',''))
for tag in d.select('script,style'):tag.decompose()
for tag in d.select('span,font'):tag.unwrap()
# 保留表格结构，使用局部滚动容器；页面本身不产生横向溢出。
for table in d.select('table'):
 div=s.new_tag('div',attrs={'class':'table-scroll','tabindex':'0'});table.wrap(div)
css='''*{box-sizing:border-box}body{margin:0;background:#f3f5f7;color:#263445;font-family:"Microsoft YaHei","Noto Sans CJK SC",sans-serif;line-height:1.95;font-size:16px}.source{max-width:920px;margin:22px auto 12px;font-size:12px;color:#687481;overflow-wrap:anywhere}main{max-width:920px;margin:0 auto 34px;background:white;border:1px solid #e3e7eb;border-radius:12px;padding:46px 58px 52px;box-shadow:0 2px 8px #23344705}header{border-bottom:1px solid #e3e7eb;margin-bottom:28px;padding-bottom:24px}h1{font-size:26px;line-height:1.65;font-weight:650;color:#18324b;margin:0 0 12px}header p{font-size:13px;color:#68798a;margin:0}p{margin:0 0 20px}a{color:#34668c;text-decoration-color:#bbcbd9}table{border-collapse:collapse;min-width:700px;width:100%;font-size:14px;line-height:1.7}td,th{border:1px solid #d9e0e5;padding:8px;vertical-align:top}td p,th p{margin:0 0 6px}.table-scroll{overflow-x:auto;max-width:100%;margin:24px 0}article{overflow-wrap:anywhere}h2{font-size:20px}h3{font-size:17px}@media(max-width:600px){.source{margin:14px 12px 10px}main{margin:0 10px 20px;padding:28px 22px}h1{font-size:22px}body{font-size:15px}}@media print{body{background:white}main{border:0;box-shadow:none;margin:0;padding:15px}.table-scroll{overflow:visible}table{min-width:0;font-size:10px}}'''
html=f'''<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>关于印发《项目支出绩效评价管理办法》的通知</title><style>{css}</style></head><body><div class="source">原网址：<a href="{url}">{url}</a></div><main><header><h1>关于印发《项目支出绩效评价管理办法》的通知</h1><p>发布机构：财政部　发布日期：2020年3月18日</p></header><article>{d.decode_contents()}</article></main></body></html>'''
f=a/'财政部项目支出绩效评价管理办法_财预2020年10号.html';f.write_text(html,encoding='utf-8')
out=BeautifulSoup(html,'html.parser');assert original==re.sub(r'\s+','',out.article.get_text())
assert len(out.select('article table'))==2
print('逐段文字及数字校验一致；正文',len(original),'字；表格2个；原文图片0；原正文独立附件链接0（附1—3在正文内）。')
for file in a.iterdir():print(file.name,file.stat().st_size,hashlib.sha256(file.read_bytes()).hexdigest())
