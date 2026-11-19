from pathlib import Path
import shutil,re,json,hashlib
b=Path('/root/Work/work261116/工作区/2026_1116_01'); old=b/'第02轮'; new=b/'第03轮'; w=new/'制作核验'
shutil.copytree(old/'输入',new/'输入',dirs_exist_ok=True)
shutil.copytree(old/'标准答案附件',new/'标准答案附件',dirs_exist_ok=True)
for f in ['公开输入来源与哈希.json','角色3独立复算.py']:
 shutil.copy2(old/'制作核验'/f,w/f)
shutil.copy2(old/'制作核验/角色4/独立标答.md',new/'标准答案文本.md')
p=new/'输入/题干.md';s=p.read_text();s=s.replace('将硫酸盐变更、常规污染物总量、工程与运行条件落实到可执行的启动或扩容条件。','将硫酸盐变更、常规污染物总量、工程与运行条件落实到可执行的启动或扩容条件。提出分厂及共同排口的流量、水质监测安排，以及超出核定浓度、流量或总量条件时的处置动作。');p.write_text(s)
s=(old/'评分标准.md').read_text().replace('共36项；第1、2、5、8、11、12、23、34项各2分，其余各3分','共38项；第1、2、5、8、11、12、23、36项各2分，第32、33、34项各1分，其余各3分')
s=s.replace('；原表舍入95.64/101.28可接受，将远期正文44.517列为需更正的笔误。','；原表舍入95.64/101.28可接受。')
lines=s.splitlines();out=[]
for line in lines:
 m=re.match(r'(\d+)\.（',line)
 if m:
  n=int(m[1])
  if n==32:
   out += ['32.（1分）按题给一级A参数核出长桦近期4000m³/d新增COD/氨氮/TP日负荷为200/20/2kg/d；上游有数值错误时，对本项正确且一致的计算适用承前保护。','33.（1分）按同边界新增负荷减可用削减，核出COD/氨氮/TP净增加量180/14/1kg/d；正确沿用上游新增负荷或信用的计算适用承前保护。','34.（1分）根据同边界净量判断近期4000m³/d全量接纳尚不满足题设零新增条件；上游数值错误时，按其所算净量正确运用三项均不新增的条件判断可得分。']
   continue
  if n>=33:line=re.sub(r'^\d+',str(n+2),line)
 out.append(line)
(new/'评分标准.md').write_text('\n'.join(out)+'\n')
rows=re.findall(r'^\d+\.（(\d+)分）', '\n'.join(out),re.M);assert len(rows)==38 and sum(map(int,rows))==100
# Rebuild single 12-field table using the prior vetted narrative and source notes, replacing changed fields.
fields=[]
for line in (old/'题目.md').read_text().splitlines()[2:]:
 k,v=line[2:-2].split(' | ',1);fields.append((k,v))
replace={'题目-文字':(new/'输入/题干.md').read_text(),'考点rubric':(new/'评分标准.md').read_text(),'标准答案-文本':(new/'标准答案文本.md').read_text()}
result=[]
for k,v in fields:
 if k in replace:v=replace[k].strip().replace('|','&#124;').replace('\n','<br>')
 if k=='题目-附件':v=v.replace('合并按一个材料体系计仍有7项','合并按一份独立PDF材料计，为5份独立PDF原件、6个PDF文件，共475页；另有2份DOCX，不计入PDF份数和页数')
 result.append('| '+k+' | '+v+' |')
assert len(result)==12
(new/'题目.md').write_text('| 字段 | 内容 |\n| --- | --- |\n'+'\n'.join(result)+'\n')
print('第03轮校订完成：38项，100分，Word/Excel复用同内容原参考文件。')
