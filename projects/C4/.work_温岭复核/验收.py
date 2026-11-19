from pathlib import Path
from decimal import Decimal as D
from hashlib import sha256
from urllib.parse import unquote, urlparse
import importlib.util
import json
import re

from bs4 import BeautifulSoup
from playwright.sync_api import sync_playwright
import pymupdf as fitz

WORK=Path(__file__).resolve().parent
spec=importlib.util.spec_from_file_location('maker',WORK/'制作题包.py')
maker=importlib.util.module_from_spec(spec); spec.loader.exec_module(maker)
OUT=maker.OUT; ATT=maker.ATT

# 独立按十进制运算验证正文中的关键数值，而非从正文抄取计算结果。
q=D('4.184'); life=D('853'); industry=D('4624')
sludge_day=D('250')*(1-D('.85'))/(1-D('.4'))
sludge_year=D('85000')*(1-D('.85'))/(1-D('.4'))
burn_days=D('8000')/D(24)
assert sludge_day==D('62.5')
remainder=sludge_year-sludge_day*burn_days
limits=[]
for s,h,t in [(D(35),D('575.57'),D(4395)),(D('62.5'),D('686.4'),D(6500))]:
    min_i=(D(700)*t/q-(D(700)-s)*life-s*h)/(industry-life)
    max_l=D(700)-s-min_i
    reconstructed=q*(max_l*life+min_i*industry+s*h)/D(700)
    assert abs(reconstructed-t)<D('1e-20')
    assert min_i>=0 and max_l>=0
    limits.append({'sludge_t_d':str(s),'minimum_industrial_t_d':str(min_i),'maximum_domestic_t_d':str(max_l)})
capacity=sum(D(x['maximum_domestic_t_d']) for x in limits)
assert abs(capacity-D('1130.476717938499'))<D('1e-12')
assert (D(limits[1]['minimum_industrial_t_d'])+D('62.5'))/D(700)<=D('.3')
heat1=(D(600)*life+D(65)*industry+D(35)*D('575.57'))/D(700)
heat3=(D(490)*life+D('147.5')*industry+D('62.5')*D('686.4'))/D(700)
assert abs(heat1-D('1189.292785714286'))<D('1e-12')
assert abs(heat3-D('1632.728571428571'))<D('1e-12')
emissions={}
for poll,c,old_all,after_four,old12,old3 in [
    ('NOx',D(75),D('387.164'),D('363.52'),D(256),D('107.52')),
    ('SO2',D(30),D('219.751'),D('203.2'),D('102.4'),D('100.8')),
    ('烟尘',D(10),D('41.404'),D('39.04'),D('25.6'),D('13.44')),
]:
    single=c*D(168000)*D(8000)/D(10)**9
    four=old_all-after_four
    assert after_four-old12==old3
    phase=after_four-old12+single
    both=phase-old3+single
    assert both==single*2
    reported_first=old_all-old12+single
    reported_both=reported_first-old3+single
    assert reported_both-four==both
    emissions[poll]={k:str(v) for k,v in dict(single=single,retired_four=four,phase1=phase,phase3=single,both=both,reported_first=reported_first,reported_both=reported_both).items()}
assert D(emissions['NOx']['both'])==D('201.6')
assert D(emissions['SO2']['both'])==D('80.64')
assert D(emissions['烟尘']['both'])+D('1.6')==D('28.48')

# 保持单一Markdown表格和字段顺序，考点及答案不进入输入目录。
text=(OUT/'题目.md').read_text()
lines=text.splitlines()
expected=['一级行业','二级行业','L1职业簇','L2职业','任务名称','任务类型','题目-文字','题目-附件','考点rubric','作答思路','标准答案-文本','标准答案-附件']
assert len(lines)==14
assert [ln.split('|')[1].strip() for ln in lines[2:]]==expected
assert all(len(ln.split('|'))==4 for ln in lines)
assert lines[-1].split('|')[2].strip()=='无（标准答案仅用文字说明）'
assert len(maker.RUBRICS)==23 and sum(p for p,_ in maker.RUBRICS)==100
assert not any('是否' in criterion for _,criterion in maker.RUBRICS)
assert len(list(ATT.iterdir()))==9
assert not any(any(w in p.name for w in ['答案','评分','计算','底表','说明']) for p in ATT.iterdir())
listed=re.findall(r'\[附件/([^\]]+)\]',lines[9])
assert set(listed)=={p.name for p in ATT.iterdir()}
assert 'docx' in maker.PROMPT and '不要求制作表格' in maker.PROMPT

# 对源值作原PDF文本定位，防止仅对脚本中的常量自洽。
source_checks=[]
for source in maker.SOURCES:
    p=ATT/source['name']
    if p.suffix!='.pdf': continue
    d=fitz.open(p)
    source_checks.append({'file':p.name,'pages':len(d),'sha256':sha256(p.read_bytes()).hexdigest(),'all_pages_parse':all(bool(pg.get_displaylist()) for pg in d)})
d1=fitz.open(ATT/maker.SOURCES[0]['name']); d3=fitz.open(ATT/maker.SOURCES[1]['name'])
for doc,pn,words in [(d1,177,['853','4624','575.57','4395','7325','1204.83']),
                      (d3,174,['6500','14235','8000','147.5','62.5']),
                      (d3,151,['41.404','39.04','219.751','203.2','387.164','363.52']),
                      (d3,421,['231.964','225.244','107.520','30.844'])]:
    t=doc[pn-1].get_text()
    for w in words: assert w in t,(pn,w)

browser_checks=[]
with sync_playwright() as p:
    browser=p.chromium.launch(headless=True,args=['--no-sandbox'])
    for source in maker.SOURCES:
        if not source['name'].endswith('.html'): continue
        for width in [1280,390]:
            context=browser.new_context(viewport={'width':width,'height':1000},offline=True)
            page=context.new_page()
            page.goto((ATT/source['name']).as_uri(),wait_until='load')
            result=page.evaluate('''() => ({width:innerWidth,scrollWidth:document.documentElement.scrollWidth,title:document.title,paragraphs:document.querySelectorAll('article p').length,hasScript:!!document.querySelector('script'),externalResources:[...document.querySelectorAll('img,script,link')].map(x=>x.src||x.href)})''')
            assert result['scrollWidth']<=width,result
            assert not result['hasScript'] and not result['externalResources']
            assert result['paragraphs']>=8
            for href in page.locator('a').evaluate_all('(els)=>els.map(e=>e.getAttribute("href"))'):
                if not href.startswith('http'): assert (ATT/unquote(href)).exists(),href
            screenshot=WORK/f"网页验收_{source['id']}_{width}.png"
            page.screenshot(path=str(screenshot),full_page=True)
            browser_checks.append(dict(file=source['name'],viewport=width,offline=True,**result))
            context.close()
    browser.close()

report={'checks_passed':True,'score':100,'rubrics':23,'input_files':9,'single_table':True,'sludge_remainder_t_y':str(remainder),'thermal':limits,'maximum_domestic_t_d':str(capacity),'emissions':emissions,'pdf':source_checks,'browser':browser_checks}
(WORK/'综合验收结果.json').write_text(json.dumps(report,ensure_ascii=False,indent=2))
print(json.dumps({k:report[k] for k in ['checks_passed','score','rubrics','input_files','single_table','sludge_remainder_t_y','maximum_domestic_t_d']},ensure_ascii=False))
