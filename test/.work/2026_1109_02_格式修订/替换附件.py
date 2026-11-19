from pathlib import Path
from bs4 import BeautifulSoup
from docx import Document
from docx.shared import Pt,Cm
from docx.oxml.ns import qn
import shutil,re,zipfile
root=Path('题目收集/2026_1109_02');out=root/'附件';work=Path('.work/2026_1109_02_格式修订')
for stem in ['上海市评估结果和长护险待遇衔接通知（2022年）','上海市长护险个人负担费用补贴通知（2023年）']:
 src=out/(stem+'.html');soup=BeautifulSoup(src.read_text(),'html.parser');body=soup.select_one('article section');url=soup.select_one('.source a')['href'];meta=soup.select_one('header small').get_text()
 assert not body.find_all(['table','img','a'])
 paras=[p.get_text() for p in body.find_all('p') if p.get_text().strip()]
 d=Document();sect=d.sections[0];sect.top_margin=sect.bottom_margin=Cm(2);sect.left_margin=sect.right_margin=Cm(2.2)
 normal=d.styles['Normal'];normal.font.name='Arial';normal.font.size=Pt(11);normal.element.rPr.rFonts.set(qn('w:eastAsia'),'宋体');normal.paragraph_format.line_spacing=1.3;normal.paragraph_format.space_after=Pt(7)
 d.add_heading(stem,0);d.add_paragraph('官方网页正文转排');d.add_paragraph('原网址：'+url);d.add_paragraph(meta)
 for text in paras:d.add_paragraph(text)
 dst=out/(stem+'.docx');d.save(dst)
 check=Document(dst);actual=[p.text for p in check.paragraphs][4:];assert actual==paras
 with zipfile.ZipFile(dst) as z:assert z.testzip() is None
 shutil.move(src,work/src.name)
 print(dst.name,len(paras),'段逐字核验通过')
src=out/'上海市长期护理保险试点办法（2021年）.html';shutil.move(src,work/src.name)
shutil.copy2(work/'试点办法.pdf',out/'上海市长期护理保险试点办法（2021年）.pdf')
p=root/'题目.md';s=p.read_text()
s=s.replace('共6份独立公开材料，均已取得。HTML为官方网页完整正文提取排版，来源网址在文件顶部。','共6份独立公开材料：3份官方原始PDF、2份官方网页正文转排Word、1份离线HTML。转排文件保留完整正文并标明原网址和整理性质。')
s=s.replace('上海市长期护理保险试点办法（2021年）.html','上海市长期护理保险试点办法（2021年）.pdf').replace('沪府办规〔2021〕15号，2022年1月1日起施行。','沪府办规〔2021〕15号，官方原件12页，2022年1月1日起施行。')
for stem in ['上海市评估结果和长护险待遇衔接通知（2022年）','上海市长护险个人负担费用补贴通知（2023年）']:s=s.replace(stem+'.html',stem+'.docx')
s=s.replace('沪医保待遇发〔2022〕36号，2022年9月15日。','沪医保待遇发〔2022〕36号，2022年9月15日，官方网页正文转排Word。').replace('沪民规〔2023〕1号，2023年1月1日起实施。','沪民规〔2023〕1号，2023年1月1日起实施，官方网页正文转排Word。')
p.write_text(s)
files=list(out.iterdir());assert len(files)==6 and sum(x.suffix=='.html' for x in files)==1
print('当前附件：3PDF＋2DOCX＋1HTML')
