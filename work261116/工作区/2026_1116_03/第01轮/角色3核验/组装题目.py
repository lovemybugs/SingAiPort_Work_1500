from pathlib import Path
import re
r=Path(__file__).resolve().parents[1]
prompt=(r/'输入/题干.md').read_text()
body,attachment=prompt.split('## 公开附件',1)
body=body.split('\n',1)[1].strip()
attachment=attachment.strip().replace('`附件/','`输入/附件/')
rubric=(r/'角色3核验/考点草稿.md').read_text().strip()
answer=(r/'角色4核验/文字标答草稿.md').read_text().strip()
answer=answer.split('\n',1)[1].strip()
plain=[]
for line in answer.splitlines():
    if line.startswith('|集合|') or line.startswith('|---'): continue
    if line.startswith('|'):
        a=line[1:-1].split('|')
        line=f'集合{a[0]}：{a[1]}站、{a[2]}车、{a[3]}人、{a[4]}万元；资源可行={a[5]}' + ('；等效最优。' if a[6] else '。')
    plain.append(line)
answer='\n'.join(plain)
thought='先按2021年12月审查时点确定三份材料的版本和效力，重建现状—规划等级—近期任务—投资明细的对象对应。分别解决近期等级、项目边界和既有车辆增量的证据冲突；城市普通站、水上专业站、乡镇队按各自适用范围处理。再用明确的比较约定构造三新站各情景的单站需求，检查全部可选集合的资金和单班人员约束，按站数及大目湾优先序取最优，逐类计算全开缺口。最后把可以核定的数值、更正事项、须补充的资格和工程证据写成可执行的会审意见，工作簿用公式连接参数、方案与结果。'
rows=[('一级行业','政府与公共服务'),('二级行业','政府机关与公共管理'),('L1职业簇','公务员'),('L2职业','公共事业管理'),('任务名称','象山县近期消防站建设任务书修订与分期启动安排'),('任务类型','数据、财务与业务运营'),('题目-文字',body),('题目-附件',attachment),('考点rubric',rubric),('作答思路',thought),('标准答案-文本',answer),('标准答案-附件','标准答案附件/象山县近期消防建设会审工作簿.xlsx：对应唯一交付产物，含会审意见、逐对象证据与任务、原投资核对、可改等级和资源上限的公式化情景比较及补正条件。')]
def cell(x):return x.replace('|','&#124;').replace('\n','<br>')
s='| 字段 | 内容 |\n| --- | --- |\n'+'\n'.join('| '+cell(k)+' | '+cell(v)+' |' for k,v in rows)+'\n'
(r/'题目.md').write_text(s)
assert len(rows)==12
scores=[int(x) for x in re.findall(r'^\d+\. 【(\d+)分】',rubric,re.M)]
assert len(scores)>=20 and sum(scores)==100
print('12字段',len(scores),'考点',sum(scores),'分',len(s),'字元')
