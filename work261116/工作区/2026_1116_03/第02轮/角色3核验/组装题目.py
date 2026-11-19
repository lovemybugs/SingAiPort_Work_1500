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
thought='先按历史时点和项目身份对齐现状、近期等级、建设任务及估算，核实采用的标准版本与范围。重建逐站与分类车辆总量，以题设诊断构造全部差额归属状态，逐站计算保留、最低净购、建成总量及同班需要。将升级和新建费用计入约定批次，先在原额度下比较基线与跨状态可行集合，再在已定首批数量的授权内求两批额度区间及最近调整，另核全启用人员上界。最后把数学比较、额度预留、可下达任务和实际采购补证条件区分，给出可执行的会审处理意见。'
rows=[('一级行业','政府与公共服务'),('二级行业','政府机关与公共管理'),('L1职业簇','公务员'),('L2职业','公共事业管理'),('任务名称','象山县近期消防建设与装备采购批次会审'),('任务类型','数据、财务与业务运营'),('题目-文字',body),('题目-附件',attachment),('考点rubric',rubric),('作答思路',thought),('标准答案-文本',answer),('标准答案-附件','标准答案附件/象山县消防建设采购批次会审工作簿.xlsx：对应唯一交付产物，含会审意见、对象任务、原投资与采购核对、差额状态、两批稳健选择和额度调整、人员保障及采用条件；保留实际公式和可改参数联动。')]
def cell(x):return x.replace('|','&#124;').replace('\n','<br>')
s='| 字段 | 内容 |\n| --- | --- |\n'+'\n'.join('| '+cell(k)+' | '+cell(v)+' |' for k,v in rows)+'\n'
(r/'题目.md').write_text(s)
assert len(rows)==12
scores=[int(x) for x in re.findall(r'^\d+\. 【(\d+)分】',rubric,re.M)]
assert len(scores)>=20 and sum(scores)==100
print('12字段',len(scores),'考点',sum(scores),'分',len(s),'字元')
